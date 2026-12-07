using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Native.Contracts;

namespace Microsoft.M365Tool.Native.Outlook;

internal sealed partial class NativeReader(HttpClient http, INativeSession session)
{
    private const int MaxWireBytes = 8 * 1024 * 1024;
    private int requestCount;

    public async Task<JsonNode> ExecuteAsync(NativeRequest request, CancellationToken ct)
    {
        NativePolicy.ValidateRequest(request);
        if (!string.Equals(request.Account!.TenantId, session.Binding.TenantId, StringComparison.OrdinalIgnoreCase) ||
            !string.Equals(request.Account.ObjectId, session.Binding.ObjectId, StringComparison.OrdinalIgnoreCase))
            throw new NativeException("NATIVE_ACCOUNT_MISMATCH", "The request and authenticated account differ. Register the intended account before reading.");
        return request.Operation switch
        {
            "listFolders" => await ListFoldersAsync(ct),
            "listMessages" => await ListMessagesAsync(request, ct),
            "getMessage" => MapMessage(await GetItemAsync(request.ItemId!, true, request.Plain, ct)),
            "getConversation" => await GetConversationAsync(request, ct),
            "listAttachments" => MapAttachments(await GetItemAsync(request.ItemId!, false, true, ct)),
            "listCalendarEvents" => await ListCalendarEventsAsync(request, ct),
            _ => throw new NativeException("NATIVE_UNSUPPORTED", "This reader supports only folder, message, attachment-metadata and bounded own-calendar reads.")
        };
    }

    private async Task<string> ResolveFolderAsync(string folder, CancellationToken ct)
    {
        var known = folder == "msgfolderroot" ? "msgfolderroot" :
            NativeIds.TryWellKnownFolder(folder, out var name) ? name : "";
        if (known.Length == 0) return NativeIds.Decode(folder, session.Binding, "folder");
        var result = await ReadAsync("GetFolder", new JsonObject
        {
            ["__type"] = "GetFolderRequest:#Exchange",
            ["FolderShape"] = Shape("FolderResponseShape", "IdOnly"),
            ["FolderIds"] = new JsonArray(Id("DistinguishedFolderId", known))
        }, ct);
        var id = result.Object("Folders").Items().FirstOrDefault().Object("FolderId").Text("Id");
        if (id.Length == 0)
            throw new NativeException("NATIVE_FOLDER", "Exchange did not resolve the folder. Run mail folders and use a returned native folder ID.");
        return id;
    }

    private async Task<JsonArray> ListFoldersAsync(CancellationToken ct)
    {
        var root = await ResolveFolderAsync("msgfolderroot", ct);
        var output = new JsonArray();
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var offset = 0;
        for (var page = 0; page < 20; page++)
        {
            var result = await ReadAsync("FindFolder", new JsonObject
            {
                ["__type"] = "FindFolderRequest:#Exchange",
                ["FolderShape"] = Shape("FolderResponseShape", "Default", "UnreadCount", "ChildFolderCount", "ParentFolderId"),
                ["ParentFolderIds"] = new JsonArray(Id("FolderId", root)),
                ["Traversal"] = "Deep", ["Paging"] = Paging(offset, 50)
            }, ct);
            var folderRoot = result.Object("RootFolder");
            foreach (var folder in folderRoot.Object("Folders").Items())
            {
                var id = folder.Object("FolderId").Text("Id");
                if (!seen.Add(id))
                    throw new NativeException("NATIVE_PAGING", "Folder enumeration changed while paging. Retry the bounded folder read.");
                var parent = folder.Object("ParentFolderId").Text("Id");
                output.Add(new JsonObject
                {
                    ["id"] = NativeIds.Encode(id, session.Binding, "folder"),
                    ["displayName"] = folder.Text("DisplayName"),
                    ["totalItemCount"] = folder.Number("TotalCount"),
                    ["unreadItemCount"] = folder.Number("UnreadCount"),
                    ["childFolderCount"] = folder.Number("ChildFolderCount"),
                    ["parentFolderId"] = parent.Length > 0 ? NativeIds.Encode(parent, session.Binding, "folder") : null
                });
            }
            if (IsLastPage(folderRoot)) return output;
            var next = folderRoot.Number("IndexedPagingOffset");
            if (next is null || next <= offset || next > int.MaxValue)
                throw new NativeException("NATIVE_PAGING", "Exchange omitted a valid folder continuation. Retry the bounded folder read.");
            offset = (int)next;
        }
        throw new NativeException("NATIVE_FOLDER_LIMIT", "Folder enumeration exceeded 1000 entries. No partial list is reported; use a well-known folder with mail inbox.");
    }

    private async Task<JsonObject> ListMessagesAsync(NativeRequest request, CancellationToken ct)
    {
        var folder = request.Folder ?? "Inbox";
        var folderId = await ResolveFolderAsync(folder, ct);
        var knownFolder = NativeIds.TryWellKnownFolder(folder, out var known);
        var sent = knownFolder ? known == "sentitems" :
            folderId == await ResolveFolderAsync("sentitems", ct);
        // WHY: listings are where consumers first see a message, so the read-only classification hints
        // (categories, importance, sensitivity, Focused or Other) travel with them in the same FindItem.
        var body = new JsonObject
        {
            ["__type"] = "FindItemRequest:#Exchange",
            ["ItemShape"] = Shape("ItemResponseShape", "Default",
                ["IsRead", "DateTimeReceived", "DateTimeSent", "ConversationId",
                    "ToRecipients", "CcRecipients", "ReplyTo", .. NativeHints.MailFields]),
            ["ParentFolderIds"] = new JsonArray(Id("FolderId", folderId)),
            ["Traversal"] = "Shallow", ["Paging"] = Paging(request.Skip, request.Top),
            ["SortOrder"] = new JsonArray(new JsonObject
            {
                ["__type"] = "SortResults:#Exchange", ["Order"] = "Descending",
                ["Path"] = Id("PropertyUri", sent ? "DateTimeSent" : "DateTimeReceived", "FieldURI")
            })
        };
        if (request.UnreadOnly) body["ViewFilter"] = "Unread";
        var result = await ReadAsync("FindItem", body, ct);
        var root = result.Object("RootFolder");
        var items = root.Object("Items").Items().ToArray();
        var more = !IsLastPage(root);
        var next = root.Number("IndexedPagingOffset");

        // Existing CLI pagination advances by top. Refuse a cursor we cannot represent faithfully.
        if (more && (items.Length != request.Top || next != request.Skip + request.Top))
            throw new NativeException("NATIVE_PAGING", "Exchange returned a nonstandard continuation. Retry with a smaller --top; this module will not silently skip messages.");
        var messages = items.Select(MapMessage).ToArray();

        // FindItem can omit recipient arrays even when requested. Bounded metadata-only GetItem batches
        // reuse this authenticated host and avoid downloading unrelated bodies merely to identify an alias.
        for (var offset = 0; offset < items.Length; offset += 25)
        {
            var missing = items.Skip(offset).Take(25).Where(i =>
                i.Object("ToRecipients").ValueKind != JsonValueKind.Array &&
                i.Object("CcRecipients").ValueKind != JsonValueKind.Array).ToArray();
            if (missing.Length == 0) continue;
            var metadata = await ReadAsync("GetItem", new JsonObject
            {
                ["__type"] = "GetItemRequest:#Exchange",
                ["ItemShape"] = Shape("ItemResponseShape", "IdOnly", "ToRecipients", "CcRecipients", "ReplyTo"),
                ["ItemIds"] = new JsonArray(missing.Select(i =>
                    (JsonNode)Id("ItemId", i.Object("ItemId").Text("Id"))).ToArray())
            }, ct, allowMultiple: true);
            var expected = missing.Select(i => i.Object("ItemId").Text("Id")).ToHashSet(StringComparer.Ordinal);
            foreach (var item in metadata.Items())
            {
                var id = item.Object("ItemId").Text("Id");
                if (!expected.Remove(id))
                    throw new NativeException("NATIVE_ITEM", "Recipient metadata returned an unexpected item. Refresh the bounded folder page.");
                var index = Array.FindIndex(items, i => i.Object("ItemId").Text("Id") == id);
                messages[index]["toRecipients"] = Addresses(item.Object("ToRecipients"));
                messages[index]["ccRecipients"] = Addresses(item.Object("CcRecipients"));
                messages[index]["replyTo"] = Addresses(item.Object("ReplyTo"));
                messages[index]["recipientsAvailable"] = item.Object("ToRecipients").ValueKind == JsonValueKind.Array ||
                    item.Object("CcRecipients").ValueKind == JsonValueKind.Array;
            }
        }
        return new JsonObject
        {
            ["messages"] = new JsonArray(messages.Cast<JsonNode>().ToArray()),
            ["hasMore"] = more, ["nextOffset"] = more ? next : null,
            ["timeBasis"] = sent ? "sent" : "received",
            ["total"] = root.Number("TotalItemsInView")
        };
    }

    private async Task<JsonElement> GetItemAsync(string scopedId, bool includeBody, bool plain, CancellationToken ct)
    {
        var id = NativeIds.Decode(scopedId, session.Binding, "item");
        var result = await ReadAsync("GetItem", new JsonObject
        {
            ["__type"] = "GetItemRequest:#Exchange", ["ItemShape"] = MessageShape(includeBody, plain),
            ["ItemIds"] = new JsonArray(Id("ItemId", id))
        }, ct);
        var item = result.Object("Items").Items().FirstOrDefault();
        if (item.Object("ItemId").Text("Id") != id)
            throw new NativeException("NATIVE_ITEM", "Exchange did not return the requested item. List messages again to refresh its source ID.");
        return item;
    }

    private static JsonObject MessageShape(bool includeBody, bool plain)
    {
        var fields = new List<string>
        {
            "IsRead", "DateTimeReceived", "DateTimeSent", "InternetMessageId", "ConversationId",
            "Sender", "ToRecipients", "CcRecipients", "ReplyTo", "Attachments", "WebClientReadFormQueryString"
        };
        fields.AddRange(NativeHints.MailFields);
        if (includeBody) fields.Add("Body");
        var shape = Shape("ItemResponseShape", "Default", fields.ToArray());
        shape["BodyType"] = plain ? "Text" : "HTML";

        // WHY: callers that receive a body must be able to withhold Highly Confidential content, so the Purview
        // (MIP) label travels with it. Requesting the msip_labels named property in this same GetItem avoids a
        // second round trip per message; metadata-only reads (attachment listing) do not need it.
        if (includeBody) shape["AdditionalProperties"]!.AsArray().Add(NativeLabels.Property());
        return shape;
    }

    private JsonObject MapMessage(JsonElement item)
    {
        var id = item.Object("ItemId");
        var message = new JsonObject
        {
            ["id"] = NativeIds.Encode(id.Text("Id"), session.Binding, "item"),
            ["changeKey"] = id.Text("ChangeKey"),
            ["subject"] = item.Text("Subject"),
            ["from"] = Address(item.Object("From")),
            ["sender"] = Address(item.Object("Sender")),
            ["toRecipients"] = Addresses(item.Object("ToRecipients")),
            ["ccRecipients"] = Addresses(item.Object("CcRecipients")),
            ["replyTo"] = Addresses(item.Object("ReplyTo")),
            ["recipientsAvailable"] = item.Object("ToRecipients").ValueKind == JsonValueKind.Array ||
                item.Object("CcRecipients").ValueKind == JsonValueKind.Array,
            ["receivedDateTime"] = item.TextOrNull("DateTimeReceived"),
            ["sentDateTime"] = item.TextOrNull("DateTimeSent"),
            ["createdDateTime"] = item.TextOrNull("DateTimeCreated"),
            ["lastModifiedDateTime"] = item.TextOrNull("LastModifiedTime"),
            ["isRead"] = item.Boolean("IsRead"),
            ["isDraft"] = item.Boolean("IsDraft"),
            ["hasAttachments"] = item.Boolean("HasAttachments"),
            ["bodyPreview"] = item.Text("Preview"),
            ["importance"] = item.Text("Importance").ToLowerInvariant(),
            ["internetMessageId"] = item.TextOrNull("InternetMessageId"),
            ["conversationId"] = item.Object("ConversationId").TextOrNull("Id"),
            ["nativeItemType"] = item.Text("__type")
        };
        var body = item.Object("Body");
        if (body.ValueKind == JsonValueKind.Object)
            message["body"] = new JsonObject
            {
                ["contentType"] = body.Text("BodyType").Equals("HTML", StringComparison.OrdinalIgnoreCase) ? "html" : "text",
                ["content"] = body.Text("Value")
            };

        // WHY: the label is emitted only when Exchange returned an enabled one, so unlabeled mail keeps exactly
        // its previous JSON shape and consumers that fingerprint messages see no change for it.
        var label = NativeLabels.Parse(NativeLabels.Value(item));
        if (label is not null) message["sensitivityLabel"] = label;

        // WHY: categories, a non-Normal sensitivity and the Focused/Other verdict let consumers tell work from
        // social or personal mail; each key appears only with a meaningful value, like the label above.
        NativeHints.Apply(item, message);

        // WHY: conversation reads return many messages at once and never call listAttachments, yet readers need to
        // know which files were sent; the shape already requests Attachments, so names cost no extra request.
        if (item.Object("Attachments").Items().Any()) message["attachments"] = MapAttachments(item);
        var link = item.Text("WebClientReadFormQueryString");
        if (link.Length > 0 && Uri.TryCreate(new Uri("https://outlook.office.com/owa/"), link, out var uri) &&
            uri.Scheme == "https" && uri.IsDefaultPort && uri.UserInfo.Length == 0 &&
            uri.Host is "outlook.office.com" or "outlook.office365.com" or "outlook.cloud.microsoft")
            message["webLink"] = uri.AbsoluteUri;
        return message;
    }

    private JsonArray MapAttachments(JsonElement item) => new(item.Object("Attachments").Items().Select(a =>
        (JsonNode)new JsonObject
        {
            ["id"] = NativeIds.Encode(a.Object("AttachmentId").Text("Id"), session.Binding, "attachment"),
            ["name"] = a.Text("Name"), ["contentType"] = a.Text("ContentType"),
            ["size"] = a.Number("Size"), ["isInline"] = a.Boolean("IsInline"),
            ["nativeAttachmentType"] = a.Text("__type")
        }).ToArray());

    private static JsonObject? Address(JsonElement wrapper)
    {
        var mailbox = wrapper.Object("Mailbox");

        // From/Sender wrap Mailbox; recipient arrays contain Mailbox values directly on the OWA wire.
        if (mailbox.ValueKind != JsonValueKind.Object) mailbox = wrapper;
        if (mailbox.ValueKind != JsonValueKind.Object ||
            mailbox.Object("EmailAddress").ValueKind != JsonValueKind.String) return null;
        return new JsonObject
        {
            ["emailAddress"] = new JsonObject
            {
                ["name"] = mailbox.Text("Name"), ["address"] = mailbox.Text("EmailAddress")
            }
        };
    }

    private static JsonArray Addresses(JsonElement values) =>
        new(values.Items().Select(i => (JsonNode?)Address(i)).ToArray());

    private async Task<JsonElement> ReadAsync(string action, JsonObject body, CancellationToken ct,
        bool allowMultiple = false)
    {
        if (action is not ("GetFolder" or "FindFolder" or "FindItem" or "GetItem" or "GetConversationItems") ||
            body["__type"]?.GetValue<string>() != $"{action}Request:#Exchange")
            throw new NativeException("NATIVE_OPERATION", "Only fixed native read operations are enabled.");
        for (var attempt = 0; attempt < 2; attempt++)
        {
            if (++requestCount > 24)
                throw new NativeException("NATIVE_REQUEST_LIMIT", "The bounded native read exceeded its request budget. Reduce its scope.");
            var token = await session.GetTokenAsync(attempt == 1, ct);
            var payload = new JsonObject
            {
                ["__type"] = $"{action}JsonRequest:#Exchange",
                ["Header"] = new JsonObject
                {
                    ["__type"] = "JsonRequestHeaders:#Exchange", ["RequestServerVersion"] = "V2018_01_08"
                },
                ["Body"] = body.DeepClone()
            };
            using var request = new HttpRequestMessage(HttpMethod.Post,
                $"https://outlook.office.com/owa/0/service.svc?action={action}&app=Mail");
            request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
            request.Headers.UserAgent.ParseAdd("OutlookCliNative/1.0");
            request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
            request.Headers.Add("X-AnchorMailbox", session.Binding.UserName);
            request.Headers.Add("X-Requested-With", "XMLHttpRequest");
            request.Headers.Add("Action", action);
            request.Content = new StringContent(payload.ToJsonString(), Encoding.UTF8, "application/json");
            using var response = await http.SendAsync(request, HttpCompletionOption.ResponseHeadersRead, ct);
            if (response.StatusCode == HttpStatusCode.Unauthorized && attempt == 0) continue;
            if (!response.IsSuccessStatusCode)
                throw new NativeException("NATIVE_HTTP",
                    $"Exchange returned HTTP {(int)response.StatusCode}. Check Windows sign-in, permissions and connectivity; retry reads later if throttled.");
            await using var stream = await response.Content.ReadAsStreamAsync(ct);
            using var bytes = new MemoryStream();
            var buffer = new byte[8192];
            int count;
            while ((count = await stream.ReadAsync(buffer, ct)) > 0)
            {
                if (bytes.Length + count > MaxWireBytes)
                    throw new NativeException("NATIVE_RESPONSE_LIMIT", "Exchange returned more than 8 MiB. Request fewer messages or a smaller item.");
                bytes.Write(buffer, 0, count);
            }
            using var document = JsonDocument.Parse(bytes.ToArray());
            var results = document.RootElement.Object("Body").Object("ResponseMessages").Object("Items").Items().ToArray();
            if (allowMultiple)
            {
                if (results.Length == 0 || results.Any(r => r.Text("ResponseCode") != "NoError"))
                    throw new NativeException("NATIVE_PROTOCOL", "Exchange could not return all requested item metadata. Refresh the bounded read and retry.");
                var values = new JsonArray(results.SelectMany(r => r.Object("Items").Items())
                    .Select(i => JsonNode.Parse(i.GetRawText())).ToArray());
                using var combined = JsonDocument.Parse(values.ToJsonString());
                return combined.RootElement.Clone();
            }
            if (results.Length != 1 || results[0].Text("ResponseCode") != "NoError")
            {
                var code = results.FirstOrDefault().Text("ResponseCode");
                var safeCode = code.Length is > 0 and <= 80 && code.All(c => char.IsAsciiLetterOrDigit(c) || c == '_') ? code : "unknown";
                throw new NativeException("NATIVE_PROTOCOL", $"Exchange rejected the read ({safeCode}). Refresh source IDs or use a supported native capability.");
            }
            return results[0].Clone();
        }
        throw new NativeException("NATIVE_SIGN_IN", "Exchange rejected the renewed token. Check Windows sign-in.");
    }

    private static bool IsLastPage(JsonElement root) =>
        root.Boolean("IncludesLastItemInRange") ??
        throw new NativeException("NATIVE_PAGING", "Exchange omitted pagination state. Retry with a supported module version.");

    private static JsonObject Shape(string type, string baseShape, params string[] fields) => new()
    {
        ["__type"] = $"{type}:#Exchange", ["BaseShape"] = baseShape,
        ["AdditionalProperties"] = new JsonArray(fields.Select(f => (JsonNode)Id("PropertyUri", f, "FieldURI")).ToArray())
    };

    private static JsonObject Id(string type, string value, string property = "Id") =>
        new() { ["__type"] = $"{type}:#Exchange", [property] = value };

    private static JsonObject Paging(int offset, int count) => new()
    {
        ["__type"] = "IndexedPageView:#Exchange", ["BasePoint"] = "Beginning",
        ["Offset"] = offset, ["MaxEntriesReturned"] = count
    };
}

internal static class NativeWire
{
    public static JsonElement Object(this JsonElement value, string name) =>
        value.ValueKind == JsonValueKind.Object && value.TryGetProperty(name, out var result) ? result : default;
    public static string Text(this JsonElement value, string name) => value.TextOrNull(name) ?? "";
    public static string? TextOrNull(this JsonElement value, string name) =>
        value.Object(name).ValueKind == JsonValueKind.String ? value.GetProperty(name).GetString() : null;
    public static long? Number(this JsonElement value, string name) =>
        value.Object(name).TryNumber();
    private static long? TryNumber(this JsonElement value) =>
        value.ValueKind == JsonValueKind.Number && value.TryGetInt64(out var number) ? number : null;
    public static bool? Boolean(this JsonElement value, string name) => value.Object(name).ValueKind switch
    {
        JsonValueKind.True => true, JsonValueKind.False => false, _ => null
    };
    public static IEnumerable<JsonElement> Items(this JsonElement value) =>
        value.ValueKind == JsonValueKind.Array ? value.EnumerateArray() : [];
}
