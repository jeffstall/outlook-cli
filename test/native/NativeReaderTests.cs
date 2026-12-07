using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Native.Contracts;
using Microsoft.M365Tool.Native.Outlook;
using Xunit;

namespace OutlookNative.Tests;

// Offline wire, identity and transport regressions. Failures should be reproduced here, not on mailboxes.
public sealed class NativeReaderTests
{
    private static readonly NativeAccountBinding Account = new("fixture",
        "11111111-1111-1111-1111-111111111111", "22222222-2222-2222-2222-222222222222", "fixture@example.test");

    [Theory]
    [InlineData("SendItem")]
    [InlineData("CreateItem")]
    [InlineData("UpdateItem")]
    [InlineData("DeleteItem")]
    [InlineData("getToken")]
    [InlineData("acceptMeeting")]
    [InlineData("declineMeeting")]
    [InlineData("createCalendarEvent")]
    [InlineData("markRead")]
    public void ShouldRejectUnimplementedOperationsBeforeAuthentication(string operation)
    {
        // A broad broker token must never turn an arbitrary IPC operation into a mailbox mutation.
        Assert.Equal("NATIVE_UNSUPPORTED", Assert.Throws<NativeException>(() =>
            NativePolicy.ValidateRequest(new() { Operation = operation, Account = Account })).Code);
    }

    [Theory]
    [InlineData("aud", "https://graph.microsoft.com")]
    [InlineData("appid", "00000000-0000-0000-0000-000000000000")]
    [InlineData("iss", "https://invalid.example")]
    [InlineData("exp", "1")]
    [InlineData("nbf", "invalid")]
    [InlineData("scp", "User.Read")]
    [InlineData("idtyp", "app")]
    [InlineData("oid", "33333333-3333-3333-3333-333333333333")]
    public void ShouldRejectWrongNativeTokenContext(string field, string value)
    {
        // Tokens remain resource/client/account specific; changing any trust input must fail closed.
        var claims = Claims();
        claims[field] = value;
        Assert.Throws<NativeException>(() => NativePolicy.ReadClaims(Token(claims), Account));
    }

    [Fact]
    public void ShouldAcceptExchangeDelegatedScopeWithoutChangingGraphPolicy()
    {
        // This scope is evaluated only in the native Exchange context, never by relaxing Graph rules.
        var claims = Claims();
        claims["scp"] = "Mail.ReadWrite.All";
        Assert.Equal(Account.ObjectId, NativePolicy.ReadClaims(Token(claims), Account).ObjectId);
    }

    [Fact]
    public void ShouldRejectCrossAccountAndWrongKindSourceIds()
    {
        // IDs must survive round trips without allowing a folder or another account's item to be reused.
        var id = NativeIds.Encode("opaque-item", Account, "item");
        Assert.Equal("opaque-item", NativeIds.Decode(id, Account, "item"));
        Assert.Throws<NativeException>(() => NativeIds.Decode(id, Account, "folder"));
        Assert.Throws<NativeException>(() => NativeIds.Decode(id,
            Account with { ObjectId = "33333333-3333-3333-3333-333333333333" }, "item"));
    }

    [Fact]
    public void ShouldRequireExplicitInitialSelectionAndBoundSubsequentReads()
    {
        // Broker default selection is a registration decision, not a way to silently switch later reads.
        Assert.Throws<NativeException>(() => NativePolicy.ValidateRequest(new() { Operation = "bind" }));
        Assert.Throws<NativeException>(() => NativePolicy.ValidateRequest(new()
            { Operation = "bind", AccountSelector = "fixture", UseBrokerDefault = true }));
        Assert.Throws<NativeException>(() => NativePolicy.ValidateRequest(new()
            { Operation = "listMessages", Account = Account, UseBrokerDefault = true }));
    }

    [Fact]
    public async Task ShouldMapUnreadSentListingAndRepresentContinuation()
    {
        // The accepted OWA sort/filter shape and explicit sent-time projection prevent plausible wrong results.
        JsonObject? captured = null;
        var handler = new Handler(async (request, ct) =>
        {
            var wire = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!.AsObject();
            if (request.Headers.GetValues("Action").Single() == "GetFolder")
                return Reply(new JsonObject { ["Folders"] = new JsonArray(new JsonObject { ["FolderId"] = new JsonObject { ["Id"] = "sent-id" } }) });
            captured = wire["Body"]!.AsObject();
            return Reply(new JsonObject { ["RootFolder"] = new JsonObject
            {
                ["Items"] = new JsonArray(Item("one")), ["IncludesLastItemInRange"] = false,
                ["IndexedPagingOffset"] = 1, ["TotalItemsInView"] = 2
            } });
        });
        using var http = new HttpClient(handler);
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
            { Operation = "listMessages", Account = Account, Folder = "SentItems", UnreadOnly = true, Top = 1 }, default);
        Assert.Equal("Unread", captured!["ViewFilter"]!.GetValue<string>());
        Assert.Equal("DateTimeSent", captured["SortOrder"]![0]!["Path"]!["FieldURI"]!.GetValue<string>());
        Assert.Contains(captured["ItemShape"]!["AdditionalProperties"]!.AsArray(), p => p!["FieldURI"]!.GetValue<string>() == "DateTimeSent");
        Assert.True(result["hasMore"]!.GetValue<bool>());
        Assert.False(result["messages"]![0]!["isRead"]!.GetValue<bool>());
        Assert.Equal("one", NativeIds.Decode(result["messages"]![0]!["id"]!.GetValue<string>(), Account, "item"));
    }

    [Fact]
    public async Task ShouldPreserveSentOrderingWhenNavigationReturnsAnOpaqueFolderId()
    {
        // A unified folder tree passes opaque IDs, not English names; Sent ordering must not depend on labels.
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            var wire = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!;
            if (request.Headers.GetValues("Action").Single() == "GetFolder")
            {
                Assert.Equal("sentitems", wire["FolderIds"]![0]!["Id"]!.GetValue<string>());
                return Reply(new JsonObject { ["Folders"] = new JsonArray(new JsonObject
                    { ["FolderId"] = new JsonObject { ["Id"] = "sent-id" } }) });
            }
            Assert.Equal("DateTimeSent", wire["SortOrder"]![0]!["Path"]!["FieldURI"]!.GetValue<string>());
            return Reply(new JsonObject { ["RootFolder"] = new JsonObject
                { ["Items"] = new JsonArray(Item("sent")), ["IncludesLastItemInRange"] = true } });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "listMessages", Account = Account,
            Folder = NativeIds.Encode("sent-id", Account, "folder"), Top = 1
        }, default);
        Assert.Equal("sent", result["timeBasis"]!.GetValue<string>());
    }

    [Fact]
    public async Task ShouldReturnBodyWithoutIssuingMutation()
    {
        // Detail reads request Text explicitly and must never append a mark-read or receipt operation.
        var actions = new List<string>();
        var handler = new Handler(async (request, ct) =>
        {
            actions.Add(request.Headers.GetValues("Action").Single());
            var body = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!;
            Assert.Equal("Text", body["ItemShape"]!["BodyType"]!.GetValue<string>());
            return Reply(new JsonObject { ["Items"] = new JsonArray(Item("one")) });
        });
        using var http = new HttpClient(handler);
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "getMessage", Account = Account, ItemId = NativeIds.Encode("one", Account, "item"), Plain = true
        }, default);
        Assert.Equal(["GetItem"], actions);
        Assert.Equal("fixture body", result["body"]!["content"]!.GetValue<string>());
        Assert.False(result["isRead"]!.GetValue<bool>());
        Assert.Equal("original-change", result["changeKey"]!.GetValue<string>());
    }

    [Fact]
    public async Task ShouldRequestAndMapTheSensitivityLabelWithTheBody()
    {
        // Verifies getMessage asks for msip_labels in the same GetItem and maps the enabled label, because callers
        // withhold Highly Confidential content without a second read; on failure inspect the captured ItemShape.
        const string Label = "11111111-2222-3333-4444-555555555555";
        var actions = new List<string>();
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            actions.Add(request.Headers.GetValues("Action").Single());
            var shape = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!["ItemShape"]!;
            Assert.Contains(shape["AdditionalProperties"]!.AsArray(), p =>
                p!["PropertyName"]?.GetValue<string>() == "msip_labels" &&
                p["DistinguishedPropertySetId"]!.GetValue<string>() == "InternetHeaders");
            var item = Item("one");
            item["ExtendedProperty"] = new JsonArray(new JsonObject
            {
                ["ExtendedFieldURI"] = new JsonObject
                {
                    ["DistinguishedPropertySetId"] = "InternetHeaders", ["PropertyName"] = "msip_labels",
                    ["PropertyType"] = "String"
                },
                ["Value"] = $"MSIP_Label_{Label}_Enabled=true; MSIP_Label_{Label}_SetDate=2026-11-30T10:00:00Z; " +
                    $"MSIP_Label_{Label}_Method=Standard; MSIP_Label_{Label}_Name=Highly Confidential\\Project X; " +
                    $"MSIP_Label_{Label}_SiteId=99999999-8888-7777-6666-555555555555; MSIP_Label_{Label}_ContentBits=0"
            });
            return Reply(new JsonObject { ["Items"] = new JsonArray(item) });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "getMessage", Account = Account, ItemId = NativeIds.Encode("one", Account, "item"), Plain = true
        }, default);
        Assert.Equal(["GetItem"], actions);
        Assert.Equal(Label, result["sensitivityLabel"]!["id"]!.GetValue<string>());
        Assert.Equal("Highly Confidential\\Project X", result["sensitivityLabel"]!["name"]!.GetValue<string>());
        Assert.True(result["sensitivityLabel"]!["isHighlyConfidential"]!.GetValue<bool>());
    }

    [Theory]
    [InlineData(null)]
    [InlineData("MSIP_Label_11111111-2222-3333-4444-555555555555_Enabled=false; MSIP_Label_11111111-2222-3333-4444-555555555555_Name=Highly Confidential")]
    [InlineData("not a label header")]
    public async Task ShouldOmitTheLabelWhenNoEnabledLabelIsPresent(string? value)
    {
        // Verifies unlabeled mail keeps its previous JSON shape (no sensitivityLabel key), because consumers
        // fingerprint messages and must not see a change; on failure print result to see which key appeared.
        using var http = new HttpClient(new Handler((_, _) =>
        {
            var item = Item("one");
            if (value is not null)
                item["ExtendedProperty"] = new JsonArray(new JsonObject
                {
                    ["ExtendedFieldURI"] = new JsonObject { ["PropertyName"] = "msip_labels" }, ["Value"] = value
                });
            return Task.FromResult(Reply(new JsonObject { ["Items"] = new JsonArray(item) }));
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "getMessage", Account = Account, ItemId = NativeIds.Encode("one", Account, "item"), Plain = true
        }, default);
        Assert.Null(result["sensitivityLabel"]);
        Assert.Null(result["attachments"]);
        Assert.Equal("fixture body", result["body"]!["content"]!.GetValue<string>());
    }

    [Theory]
    [InlineData("General", false)]
    [InlineData("Highly Confidential", true)]
    [InlineData("highly confidential\\Partner Extended", true)]
    [InlineData("Confidential", false)]
    public void ShouldFlagOnlyHighlyConfidentialLabelNames(string name, bool expected)
    {
        // Verifies the Highly Confidential flag follows the label's display name (sublabels included) without
        // tenant-specific GUIDs, because consumers withhold exactly these; on failure check IsHighlyConfidential.
        const string Label = "aaaaaaaa-bbbb-cccc-dddd-eeeeeeeeeeee";
        var parsed = NativeLabels.Parse($"MSIP_Label_{Label}_Enabled=True;MSIP_Label_{Label}_Name={name}")!;
        Assert.Equal(name, parsed["name"]!.GetValue<string>());
        Assert.Equal(expected, parsed["isHighlyConfidential"]!.GetValue<bool>());
        Assert.Null(NativeLabels.Parse(new string('x', 20000)));
    }

    [Fact]
    public async Task ShouldRequestAndMapClassificationHintsInTheSameRead()
    {
        // Verifies getMessage asks for Categories, Importance, Sensitivity and InferenceClassification in the same
        // GetItem and maps them (categories trimmed and de-duplicated), because consumers tell work from social or
        // personal mail with them; on failure inspect the captured ItemShape and NativeHints.Apply.
        var actions = new List<string>();
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            actions.Add(request.Headers.GetValues("Action").Single());
            var properties = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!["ItemShape"]!
                ["AdditionalProperties"]!.AsArray();
            foreach (var field in new[] { "Categories", "Importance", "Sensitivity", "InferenceClassification" })
                Assert.Contains(properties, p => p!["FieldURI"]?.GetValue<string>() == field);
            var item = Item("one");
            item["Categories"] = new JsonArray("Personal", " personal ", "", "Book Club");
            item["Importance"] = "High";
            item["Sensitivity"] = "Private";
            item["InferenceClassification"] = "Other";
            return Reply(new JsonObject { ["Items"] = new JsonArray(item) });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "getMessage", Account = Account, ItemId = NativeIds.Encode("one", Account, "item"), Plain = true
        }, default);
        Assert.Equal(["GetItem"], actions);
        Assert.Equal(["Personal", "Book Club"], result["categories"]!.AsArray().Select(c => c!.GetValue<string>()));
        Assert.Equal("high", result["importance"]!.GetValue<string>());
        Assert.Equal("private", result["sensitivity"]!.GetValue<string>());
        Assert.Equal("other", result["inferenceClassification"]!.GetValue<string>());
    }

    [Fact]
    public async Task ShouldOmitDefaultHintsAndRequestThemInListings()
    {
        // Verifies a message with no categories, Normal sensitivity and no Focused Inbox verdict keeps its previous
        // JSON shape, and that listMessages asks for the hints in its FindItem, because consumers fingerprint
        // messages and must see no change for ordinary mail; on failure print the result's keys.
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            if (request.Headers.GetValues("Action").Single() == "GetFolder")
                return Reply(new JsonObject { ["Folders"] = new JsonArray(new JsonObject
                    { ["FolderId"] = new JsonObject { ["Id"] = "inbox" } }) });
            var shape = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!["ItemShape"]!;
            Assert.Contains(shape["AdditionalProperties"]!.AsArray(),
                p => p!["FieldURI"]?.GetValue<string>() == "InferenceClassification");
            var item = Item("one");
            item["Categories"] = new JsonArray();
            item["Sensitivity"] = "Normal";
            item["InferenceClassification"] = "Focused";
            return Reply(new JsonObject { ["RootFolder"] = new JsonObject
            {
                ["Items"] = new JsonArray(item), ["IncludesLastItemInRange"] = true, ["TotalItemsInView"] = 1
            } });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "listMessages", Account = Account, Folder = "Inbox", Top = 10
        }, default);
        var message = result["messages"]![0]!;
        Assert.Null(message["categories"]);
        Assert.Null(message["sensitivity"]);
        Assert.Equal("focused", message["inferenceClassification"]!.GetValue<string>());
    }

    [Fact]
    public async Task ShouldReturnAttachmentNamesWithTheMessageWithoutAnotherRequest()
    {
        // Verifies getMessage maps the Attachments it already requested into attachments[], because conversation
        // captures never call listAttachments; on failure check the Items reply and MapAttachments.
        var actions = new List<string>();
        using var http = new HttpClient(new Handler((request, _) =>
        {
            actions.Add(request.Headers.GetValues("Action").Single());
            var item = Item("one");
            item["Attachments"] = new JsonArray(new JsonObject
            {
                ["__type"] = "FileAttachment:#Exchange", ["AttachmentId"] = new JsonObject { ["Id"] = "attachment" },
                ["Name"] = "plan.docx", ["ContentType"] = "application/msword", ["Size"] = 2048, ["IsInline"] = false
            });
            return Task.FromResult(Reply(new JsonObject { ["Items"] = new JsonArray(item) }));
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "getMessage", Account = Account, ItemId = NativeIds.Encode("one", Account, "item"), Plain = true
        }, default);
        Assert.Equal(["GetItem"], actions);
        Assert.Equal("plan.docx", result["attachments"]![0]!["name"]!.GetValue<string>());
        Assert.Equal(2048, result["attachments"]![0]!["size"]!.GetValue<long>());
    }

    [Theory]
    [InlineData(2, false)]
    [InlineData(100, true)]
    public async Task ConversationReadsRetainWholeBodiesAndExposeTheItemBound(int maximum, bool complete)
    {
        JsonObject Message(string id, string date)
        {
            var item = Item(id);
            item["ConversationId"] = new JsonObject { ["Id"] = "conversation" };
            item["DateTimeSent"] = date;
            item["Body"] = new JsonObject { ["BodyType"] = "Text", ["Value"] = new string('x', 70000) };
            return item;
        }
        var actions = new List<string>();
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            var action = request.Headers.GetValues("Action").Single();
            actions.Add(action);
            if (action == "GetItem")
            {
                var ids = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!["ItemIds"]!.AsArray();
                return Reply(new JsonObject { ["Items"] = new JsonArray(ids.Select(id =>
                    (JsonNode)Message(id!["Id"]!.GetValue<string>(), id["Id"]!.GetValue<string>() == "seed" ?
                        "2026-11-20T12:00:00Z" : "2026-11-01T12:00:00Z")).ToArray()) });
            }
            Assert.Equal("GetConversationItems", action);
            var body = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!;
            Assert.Equal("conversation", body["Conversations"]![0]!["ConversationId"]!["Id"]!.GetValue<string>());
            Assert.Equal(maximum, body["MaxItemsToReturn"]!.GetValue<int>());
            Assert.Equal("PrimaryOnly", body["MailboxScope"]!.GetValue<string>());
            Assert.Equal("DateOrderDescending", body["SortOrder"]!.GetValue<string>());
            return Reply(new JsonObject { ["Conversation"] = new JsonObject
            {
                ["ConversationId"] = new JsonObject { ["Id"] = "conversation" },
                ["ConversationNodes"] = new JsonArray(new JsonObject { ["Items"] = new JsonArray(
                    Message("seed", "2026-11-20T12:00:00Z"), Message("older", "2026-11-01T12:00:00Z")) })
            } });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "getConversation", Account = Account, ItemId = NativeIds.Encode("seed", Account, "item"),
            MaxItems = maximum
        }, default);
        Assert.Equal(["GetItem", "GetConversationItems", "GetItem"], actions);
        Assert.Equal(complete, result["complete"]!.GetValue<bool>());
        Assert.Equal("older", NativeIds.Decode(result["messages"]![0]!["id"]!.GetValue<string>(), Account, "item"));
        Assert.All(result["messages"]!.AsArray(), message =>
        {
            Assert.Equal(70000, message!["body"]!["content"]!.GetValue<string>().Length);
            Assert.False(message["isRead"]!.GetValue<bool>());
        });
    }

    [Fact]
    public async Task ShouldPreserveDirectRecipientMailboxesAndDistinguishReplyTo()
    {
        // Alias grouping needs actual recipient addresses before bodies; inspect shapes here on failure.
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            var wire = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!;
            if (request.Headers.GetValues("Action").Single() == "GetFolder")
                return Reply(new JsonObject { ["Folders"] = new JsonArray(new JsonObject
                    { ["FolderId"] = new JsonObject { ["Id"] = "inbox" } }) });
            var properties = wire["ItemShape"]!["AdditionalProperties"]!.AsArray()
                .Select(p => p!["FieldURI"]?.GetValue<string>()).OfType<string>().ToArray();
            Assert.Contains("ToRecipients", properties);
            Assert.Contains("CcRecipients", properties);
            Assert.Contains("ReplyTo", properties);
            Assert.DoesNotContain("Body", properties);
            var item = Item("one");
            item["ToRecipients"] = new JsonArray(new JsonObject
                { ["Name"] = "Alias", ["EmailAddress"] = "alias@example.test" });
            item["CcRecipients"] = new JsonArray(new JsonObject
                { ["Mailbox"] = new JsonObject { ["EmailAddress"] = "copy@example.test" } });
            item["ReplyTo"] = new JsonArray(new JsonObject { ["EmailAddress"] = "reply@example.test" });
            return Reply(new JsonObject { ["RootFolder"] = new JsonObject
                { ["Items"] = new JsonArray(item), ["IncludesLastItemInRange"] = true } });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
            { Operation = "listMessages", Account = Account, Folder = "Inbox", Top = 1 }, default);
        var message = result["messages"]![0]!;
        Assert.True(message["recipientsAvailable"]!.GetValue<bool>());
        Assert.Equal("alias@example.test", message["toRecipients"]![0]!["emailAddress"]!["address"]!.GetValue<string>());
        Assert.Equal("copy@example.test", message["ccRecipients"]![0]!["emailAddress"]!["address"]!.GetValue<string>());
        Assert.Equal("reply@example.test", message["replyTo"]![0]!["emailAddress"]!["address"]!.GetValue<string>());
    }

    [Fact]
    public async Task ShouldBatchMissingListRecipientsWithoutDownloadingBodies()
    {
        // FindItem omits recipients in production; one bounded GetItem batch must supply only metadata.
        var actions = new List<string>();
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            var action = request.Headers.GetValues("Action").Single();
            actions.Add(action);
            var wire = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!;
            if (action == "GetFolder")
                return Reply(new JsonObject { ["Folders"] = new JsonArray(new JsonObject
                    { ["FolderId"] = new JsonObject { ["Id"] = "inbox" } }) });
            if (action == "FindItem")
            {
                var first = Item("one");
                first.Remove("ToRecipients");
                var second = Item("two");
                second.Remove("ToRecipients");
                return Reply(new JsonObject { ["RootFolder"] = new JsonObject
                    { ["Items"] = new JsonArray(first, second), ["IncludesLastItemInRange"] = true } });
            }
            Assert.Equal("GetItem", action);
            Assert.Equal("IdOnly", wire["ItemShape"]!["BaseShape"]!.GetValue<string>());
            Assert.DoesNotContain(wire["ItemShape"]!["AdditionalProperties"]!.AsArray(),
                p => p!["FieldURI"]!.GetValue<string>() == "Body");
            Assert.Equal(2, wire["ItemIds"]!.AsArray().Count);
            var items = new JsonArray();
            foreach (var id in new[] { "two", "one" })
                items.Add(new JsonObject
                {
                    ["ItemId"] = new JsonObject { ["Id"] = id },
                    ["ToRecipients"] = new JsonArray(new JsonObject { ["EmailAddress"] = id + "@example.test" })
                });
            return Reply(new JsonObject { ["Items"] = items });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
            { Operation = "listMessages", Account = Account, Folder = "Inbox", Top = 2 }, default);
        Assert.Equal(["GetFolder", "FindItem", "GetItem"], actions);
        Assert.Equal("one@example.test", result["messages"]![0]!["toRecipients"]![0]!["emailAddress"]!["address"]!.GetValue<string>());
        Assert.True(result["messages"]![1]!["recipientsAvailable"]!.GetValue<bool>());
        Assert.False(result["messages"]![0]!["isRead"]!.GetValue<bool>());
    }

    [Fact]
    public async Task ShouldMapAttachmentMetadataWithoutRequestingBodyContent()
    {
        // Metadata uses its own source-ID kind and must not require downloading a body or attachment bytes.
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            var wire = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!;
            Assert.DoesNotContain(wire["Body"]!["ItemShape"]!["AdditionalProperties"]!.AsArray(),
                p => p!["FieldURI"]!.GetValue<string>() == "Body");
            var item = Item("one");
            item["Attachments"] = new JsonArray(new JsonObject
            {
                ["__type"] = "FileAttachment:#Exchange", ["AttachmentId"] = new JsonObject { ["Id"] = "attachment" },
                ["Name"] = "fixture.txt", ["ContentType"] = "text/plain", ["Size"] = 42, ["IsInline"] = false
            });
            return Reply(new JsonObject { ["Items"] = new JsonArray(item) });
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(new()
        {
            Operation = "listAttachments", Account = Account, ItemId = NativeIds.Encode("one", Account, "item")
        }, default);
        Assert.Equal("attachment", NativeIds.Decode(result[0]!["id"]!.GetValue<string>(), Account, "attachment"));
        Assert.Equal("fixture.txt", result[0]!["name"]!.GetValue<string>());
        Assert.Equal(42, result[0]!["size"]!.GetValue<long>());
    }

    [Fact]
    public async Task ShouldNotTreatProtocolFailureAsEmptySuccess()
    {
        // HTTP 200 can contain an OWA error; presenting that as an empty mailbox would hide failures.
        using var http = new HttpClient(new Handler((_, _) => Task.FromResult(Reply(
            new JsonObject { ["ResponseCode"] = "ErrorUnsupportedPathForQuery" }))));
        var error = await Assert.ThrowsAsync<NativeException>(() => new NativeReader(http, new Session()).ExecuteAsync(
            new() { Operation = "listMessages", Account = Account }, default));
        Assert.Equal("NATIVE_PROTOCOL", error.Code);
    }

    [Fact]
    public async Task ShouldRenewOnlyOnceOnUnauthorizedRead()
    {
        // Renewal is bounded and retains the session binding; a second 401 is not an infinite retry.
        var session = new Session();
        using var http = new HttpClient(new Handler((_, _) => Task.FromResult(new HttpResponseMessage(HttpStatusCode.Unauthorized))));
        var error = await Assert.ThrowsAsync<NativeException>(() => new NativeReader(http, session).ExecuteAsync(
            new() { Operation = "listMessages", Account = Account }, default));
        Assert.Equal("NATIVE_HTTP", error.Code);
        Assert.Equal([false, true], session.Renewals);
    }

    [Fact]
    public async Task ShouldRejectUnrepresentablePagination()
    {
        // The legacy CLI advances by top; an irregular service cursor must not silently skip messages.
        using var http = new HttpClient(new Handler((request, _) => Task.FromResult(
            request.Headers.GetValues("Action").Single() == "GetFolder"
                ? Reply(new JsonObject { ["Folders"] = new JsonArray(new JsonObject { ["FolderId"] = new JsonObject { ["Id"] = "inbox" } }) })
                : Reply(new JsonObject { ["RootFolder"] = new JsonObject
                {
                    ["Items"] = new JsonArray(Item("one")), ["IncludesLastItemInRange"] = false, ["IndexedPagingOffset"] = 99
                } }))));
        var error = await Assert.ThrowsAsync<NativeException>(() => new NativeReader(http, new Session()).ExecuteAsync(
            new() { Operation = "listMessages", Account = Account, Top = 1 }, default));
        Assert.Equal("NATIVE_PAGING", error.Code);
    }

    [Fact]
    public async Task ShouldStopCanceledReads()
    {
        // Cancellation must terminate the actual HTTP wait, not merely stop presenting its eventual result.
        using var http = new HttpClient(new Handler(async (_, ct) =>
        {
            await Task.Delay(Timeout.Infinite, ct);
            return new HttpResponseMessage(HttpStatusCode.OK);
        }));
        using var canceled = new CancellationTokenSource(TimeSpan.FromMilliseconds(50));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => new NativeReader(http, new Session()).ExecuteAsync(
            new() { Operation = "listMessages", Account = Account }, canceled.Token));
    }

    [Theory]
    [InlineData("malformed", "NATIVE_MODULE_PROTOCOL")]
    [InlineData("oversize", "NATIVE_RESPONSE_LIMIT")]
    public async Task ShouldBoundAndValidateRealSubprocessResponses(string accountId, string code)
    {
        // A real synthetic peer catches pipe buffering/limit bugs that a mocked transport would miss.
        var error = await Assert.ThrowsAsync<InvalidOperationException>(() => NativeModuleClient.InvokeAsync(
            FixturePath(), new() { Operation = "status", Account = Account with { AccountId = accountId } }));
        Assert.Contains(code, error.Message);
    }

    [Fact]
    public async Task ShouldCancelAndReapOwnedSubprocess()
    {
        // The optional module is on-demand; canceling its caller must not leave an owned helper behind.
        using var cancel = new CancellationTokenSource(TimeSpan.FromMilliseconds(250));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => NativeModuleClient.InvokeAsync(
            FixturePath(), new() { Operation = "status", Account = Account with { AccountId = "hang" } }, cancel.Token));
    }

    [Fact]
    public async Task ShouldReuseOneBoundedModuleProcessForSequentialReads()
    {
        // Process IDs/call counts detect accidental per-item launches without using real account data.
        await using var session = new NativeModuleSession(FixturePath());
        var first = await session.InvokeAsync(new() { Operation = "status", Account = Account });
        var second = await session.InvokeAsync(new() { Operation = "listFolders", Account = Account });
        Assert.Equal(first.GetProperty("processId").GetInt32(), second.GetProperty("processId").GetInt32());
        Assert.Equal(2, second.GetProperty("calls").GetInt32());
    }

    [Fact]
    public async Task ShouldDiscardACanceledSessionResponseWithoutKillingTheModule()
    {
        // Verifies: a caller-cancelled session read stops the caller's wait but lets the in-flight
        // frame finish and be discarded, so the same module process (and its warm sign-in) serves
        // the next read. Why: every abandoned UI read used to kill the process tree. Debug: a new
        // processId means the catch-all kill is back; calls == 2 means the late "slow" response was
        // returned to the next caller (frames mixed) instead of being discarded.
        await using var session = new NativeModuleSession(FixturePath());
        var first = await session.InvokeAsync(new() { Operation = "status", Account = Account });
        using var cancel = new CancellationTokenSource(TimeSpan.FromMilliseconds(50));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => session.InvokeAsync(
            new() { Operation = "status", Account = Account with { AccountId = "slow" } }, cancel.Token));
        var after = await session.InvokeAsync(new() { Operation = "listFolders", Account = Account });
        Assert.Equal(first.GetProperty("processId").GetInt32(), after.GetProperty("processId").GetInt32());
        Assert.Equal(3, after.GetProperty("calls").GetInt32());
    }

    [Fact]
    public async Task ShouldBoundFramesAndRejectPipelinedOrTruncatedInput()
    {
        // Framing must fail before unbounded allocation or interpreting another request as this response.
        foreach (var input in new[] { "{}\n{}\n", "{}", "123456789\n" })
        {
            using var stream = new MemoryStream(Encoding.UTF8.GetBytes(input));
            await Assert.ThrowsAsync<InvalidOperationException>(() => NativeJsonFrames.ReadAsync(stream, 8, default));
        }
    }

    private static string FixturePath()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null && !File.Exists(Path.Combine(directory.FullName, "package.json")))
            directory = directory.Parent;
        Assert.NotNull(directory);
        return Path.Combine(directory.FullName, "test", "fixtures", "native-module", "bin", "Debug", "net10.0", "NativeModuleFixture.dll");
    }

    private static JsonObject Claims() => new()
    {
        ["tid"] = Account.TenantId, ["oid"] = Account.ObjectId, ["aud"] = NativePolicy.Resource,
        ["appid"] = NativePolicy.ClientId, ["iss"] = $"https://sts.windows.net/{Account.TenantId}/",
        ["exp"] = DateTimeOffset.UtcNow.AddHours(1).ToUnixTimeSeconds(),
        ["scp"] = "Mail.Read", ["upn"] = Account.UserName
    };
    private static string Token(JsonObject claims) => "header." +
        Convert.ToBase64String(Encoding.UTF8.GetBytes(claims.ToJsonString())).TrimEnd('=').Replace('+', '-').Replace('/', '_') + ".signature";
    private static JsonObject Item(string id) => new()
    {
        ["__type"] = "Message:#Exchange", ["ItemId"] = new JsonObject { ["Id"] = id, ["ChangeKey"] = "original-change" },
        ["Subject"] = "Fixture", ["IsRead"] = false, ["HasAttachments"] = false,
        ["ToRecipients"] = new JsonArray(),
        ["DateTimeReceived"] = "2026-01-02T03:04:05Z", ["DateTimeSent"] = "2026-01-02T03:04:00Z",
        ["Body"] = new JsonObject { ["BodyType"] = "Text", ["Value"] = "fixture body" }
    };
    private static HttpResponseMessage Reply(JsonObject result)
    {
        result["ResponseCode"] ??= "NoError";
        var envelope = new JsonObject { ["Body"] = new JsonObject
        {
            ["ResponseMessages"] = new JsonObject { ["Items"] = new JsonArray(result) }
        } };
        return new(HttpStatusCode.OK) { Content = new StringContent(envelope.ToJsonString(), Encoding.UTF8, "application/json") };
    }
    private sealed class Handler(Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>> handle) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct) => handle(request, ct);
    }
    private sealed class Session : INativeSession
    {
        public NativeAccountBinding Binding => Account;
        public List<bool> Renewals { get; } = [];
        public Task<string> GetTokenAsync(bool renew, CancellationToken ct)
        {
            Renewals.Add(renew);
            return Task.FromResult("synthetic-token");
        }
    }
}
