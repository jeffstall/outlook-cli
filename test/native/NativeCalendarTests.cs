using System.Net;
using System.Text;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Native.Contracts;
using Microsoft.M365Tool.Native.Outlook;
using Xunit;

namespace OutlookNative.Tests;

// Offline calendar regressions use synthetic occurrences; inspect captured wire shapes on failures.
public sealed class NativeCalendarTests
{
    private static readonly NativeAccountBinding Account = new("calendar-fixture",
        "11111111-1111-1111-1111-111111111111", "22222222-2222-2222-2222-222222222222", "fixture@example.test");

    [Theory]
    [InlineData(null, "2026-11-23T08:00:00Z", 100)]
    [InlineData("2026-11-16T08:00:00Z", null, 100)]
    [InlineData("2026-11-16T08:00:00Z", "2026-11-23T08:00:00Z", null)]
    [InlineData("2026-11-16T08:00:00Z", "2026-11-23T08:00:00Z", 0)]
    [InlineData("2026-11-16T08:00:00Z", "2026-11-23T08:00:00Z", 101)]
    [InlineData("2026-11-16T08:00:00Z", "2026-11-23T08:00:01Z", 100)]
    [InlineData("2026-11-16T08:00:00Z", "2026-11-16T08:00:00Z", 100)]
    [InlineData("2026-11-16T08:00:00Z", "2026-11-15T08:00:00Z", 100)]
    [InlineData("2026-11-16", "2026-11-23T08:00:00Z", 100)]
    [InlineData("2026-11-16T08:00:00.000", "2026-11-23T08:00:00Z", 100)]
    public void ShouldRejectUnboundedOrAmbiguousCalendarRequests(string? start, string? end, int? max)
    {
        // Missing offsets or limits can silently broaden a report; all validation precedes WAM and HTTP.
        var request = Request();
        request.StartDateTime = start;
        request.EndDateTime = end;
        request.MaxItems = max;
        Assert.Equal("NATIVE_CALENDAR_WINDOW", Assert.Throws<NativeException>(() =>
            NativePolicy.ValidateRequest(request)).Code);
    }

    [Theory]
    [InlineData("folder")]
    [InlineData("item")]
    [InlineData("skip")]
    [InlineData("top")]
    [InlineData("unread")]
    public void ShouldRejectMailOptionsInsteadOfIgnoringThem(string field)
    {
        // The calendar operation has exactly one own-calendar scope, not an implicit folder/delegate mode.
        var request = Request();
        switch (field)
        {
            case "folder": request.Folder = NativeIds.Encode("other", Account, "folder"); break;
            case "item": request.ItemId = NativeIds.Encode("other", Account, "item"); break;
            case "skip": request.Skip = 1; break;
            case "top": request.Top = 50; break;
            case "unread": request.UnreadOnly = true; break;
        }
        Assert.Throws<NativeException>(() => NativePolicy.ValidateRequest(request));
    }

    [Fact]
    public void ShouldRoundTripCalendarBoundsAndRejectCallerControlledContinuationOrMailbox()
    {
        // Generated JSON must retain additive fields under NativeAOT and reject unsupported scope knobs.
        var request = Request();
        request.StartDateTime = "2026-11-16T00:00:00-08:00";
        var json = JsonSerializer.Serialize(request, NativeJsonContext.Default.NativeRequest);
        var restored = JsonSerializer.Deserialize(json, NativeJsonContext.Default.NativeRequest)!;
        NativePolicy.ValidateRequest(restored);
        Assert.Equal(request.StartDateTime, restored.StartDateTime);
        Assert.Equal(100, restored.MaxItems);
        foreach (var key in new[] { "continuation", "mailbox", "url", "token" })
        {
            var invalid = JsonNode.Parse(json)!.AsObject();
            invalid[key] = "untrusted";
            Assert.Throws<JsonException>(() =>
                JsonSerializer.Deserialize(invalid.ToJsonString(), NativeJsonContext.Default.NativeRequest));
        }
    }

    [Fact]
    public async Task ShouldExpandAndMapOccurrencesWithoutMutatingTheirState()
    {
        // Distinct occurrence IDs must survive shared series UIDs, including cancellation and exceptions.
        var items = new[] { Item("first", "Single"), Item("second", "Occurrence"), Item("third", "Exception") };
        items[1]["IsCancelled"] = true;
        items[2]["IsAllDayEvent"] = true;
        items[2]["Body"]!["Value"] = new string('x', 2100) +
            " https://teams.microsoft.com/l/meetup-join/fixture https://teams.microsoft.com.attacker.test/meet/bad";
        var actions = new List<string>();
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            var action = request.Headers.GetValues("Action").Single();
            actions.Add(action);
            var wire = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!;
            Assert.Equal("outlook.office.com", request.RequestUri!.Host);
            Assert.Equal(Account.UserName, request.Headers.GetValues("X-AnchorMailbox").Single());
            if (action == "FindItem")
            {
                Assert.Equal("CalendarPageView:#Exchange", wire["Paging"]!["__type"]!.GetValue<string>());
                Assert.Equal(100, wire["Paging"]!["MaxEntriesReturned"]!.GetValue<int>());
                Assert.Equal("calendar", wire["ParentFolderIds"]![0]!["Id"]!.GetValue<string>());
                Assert.Null(wire["SortOrder"]);
                Assert.Null(wire["Paging"]!["Offset"]);
                return FindReply(items);
            }
            Assert.Equal("GetItem", action);
            Assert.Equal("Text", wire["ItemShape"]!["BodyType"]!.GetValue<string>());
            Assert.Equal(3, wire["ItemIds"]!.AsArray().Count);
            return DetailReply(items.Reverse());
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(Request(), default);
        Assert.Equal(["FindItem", "GetItem"], actions);
        Assert.True(result["windowComplete"]!.GetValue<bool>());
        Assert.True(result["recurrenceExpanded"]!.GetValue<bool>());
        var events = result["events"]!.AsArray();
        Assert.Equal(3, events.Count);
        var occurrence = events.Single(e => e!["type"]!.GetValue<string>() == "occurrence")!;
        Assert.Equal("second", NativeIds.Decode(occurrence["id"]!.GetValue<string>(), Account, "event"));
        Assert.Throws<NativeException>(() => NativeIds.Decode(occurrence["id"]!.GetValue<string>(), Account, "item"));
        Assert.True(occurrence["isCancelled"]!.GetValue<bool>());
        Assert.True(occurrence["isSeriesInstance"]!.GetValue<bool>());
        Assert.Equal("fixture-change", occurrence["changeKey"]!.GetValue<string>());
        Assert.Equal("Pacific Standard Time", occurrence["startTimeZone"]!.GetValue<string>());
        Assert.Equal("organizer@example.test", occurrence["organizer"]!["emailAddress"]!["address"]!.GetValue<string>());
        Assert.Equal("required", occurrence["attendees"]![0]!["type"]!.GetValue<string>());
        var exception = events.Single(e => e!["type"]!.GetValue<string>() == "exception")!;
        Assert.True(exception["isAllDay"]!.GetValue<bool>());
        Assert.Equal(2000, exception["bodyPreview"]!.GetValue<string>().Length);
        Assert.True(exception["bodyPreviewTruncated"]!.GetValue<bool>());
        Assert.Single(exception["onlineMeetingUrls"]!.AsArray());

        // The installed module disables reflection. Primitive link nodes must serialize without any
        // fallback type metadata, unlike generic JsonValue wrappers that only pass in the test runtime.
        using var serialized = JsonDocument.Parse(result.ToJsonString(new JsonSerializerOptions
            { TypeInfoResolver = System.Text.Json.Serialization.Metadata.JsonTypeInfoResolver.Combine() }));
        Assert.Equal(3, serialized.RootElement.GetProperty("events").GetArrayLength());
    }

    [Fact]
    public async Task ShouldMarkCappedWindowsIncompleteWithoutInventingACursor()
    {
        // CalendarView cannot use indexed offsets; consumers must split windows and deduplicate overlaps.
        var items = new[] { Item("one") };
        using var http = new HttpClient(new Handler((request, _) => Task.FromResult(
            request.Headers.GetValues("Action").Single() == "FindItem"
                ? FindReply(items, more: true, total: 8) : DetailReply(items))));
        var input = Request();
        input.MaxItems = 1;
        var result = await new NativeReader(http, new Session()).ExecuteAsync(input, default);
        Assert.True(result["hasMore"]!.GetValue<bool>());
        Assert.False(result["windowComplete"]!.GetValue<bool>());
        Assert.Null(result["nextOffset"]);
        Assert.Equal(3, result["coverageNotes"]!.AsArray().Count);
    }

    [Fact]
    public async Task ShouldBatchOnlyWindowReturnedIdsWithinTheReadBudget()
    {
        // Larger reports must stay at one FindItem plus four bounded GetItem calls, not 100 body calls.
        var items = Enumerable.Range(0, 100).Select(i => Item($"event-{i}")).ToArray();
        var calls = 0;
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            calls++;
            if (request.Headers.GetValues("Action").Single() == "FindItem") return FindReply(items);
            var wire = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!;
            var ids = wire["ItemIds"]!.AsArray().Select(i => i!["Id"]!.GetValue<string>()).ToHashSet();
            Assert.Equal(25, ids.Count);
            return DetailReply(items.Where(i => ids.Contains(i["ItemId"]!["Id"]!.GetValue<string>())));
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(Request(), default);
        Assert.Equal(5, calls);
        Assert.Equal(100, result["events"]!.AsArray().Count);
    }

    [Theory]
    [InlineData("missing-array")]
    [InlineData("missing-paging")]
    [InlineData("master")]
    [InlineData("mail")]
    [InlineData("duplicate")]
    [InlineData("out-of-window")]
    [InlineData("too-many")]
    [InlineData("wrong-total")]
    public async Task ShouldRejectPlausibleButInvalidCalendarResponses(string fault)
    {
        // A 200/NoError envelope is insufficient: detect wrong item types, recurrence and coverage locally.
        var items = new JsonArray(Item("one"));
        if (fault == "master") items[0]!["CalendarItemType"] = "RecurringMaster";
        if (fault == "mail") items[0]!["__type"] = "Message:#Exchange";
        if (fault == "duplicate") items.Add(Item("one"));
        if (fault == "too-many") items.Add(Item("two"));
        if (fault == "out-of-window") items[0]!["Start"] = "2026-12-01T00:00:00Z";
        var root = new JsonObject { ["Items"] = items, ["IncludesLastItemInRange"] = true };
        if (fault == "missing-array") root.Remove("Items");
        if (fault == "missing-paging") root.Remove("IncludesLastItemInRange");
        if (fault == "wrong-total") root["TotalItemsInView"] = 5;
        using var http = new HttpClient(new Handler((request, _) =>
        {
            Assert.Equal("FindItem", request.Headers.GetValues("Action").Single());
            return Task.FromResult(Reply(new JsonObject { ["RootFolder"] = root }));
        }));
        var input = Request();
        input.MaxItems = fault == "too-many" ? 1 : 100;
        await Assert.ThrowsAsync<NativeException>(() =>
            new NativeReader(http, new Session()).ExecuteAsync(input, default));
    }

    [Theory]
    [InlineData("missing")]
    [InlineData("unexpected")]
    [InlineData("changed")]
    [InlineData("time")]
    [InlineData("error")]
    public async Task ShouldNotReturnPartialOrChangedOccurrenceDetails(string fault)
    {
        // GetItem races must be explicit failures, never a misleading complete calendar with missing events.
        var first = Item("one");
        var detail = Item(fault == "unexpected" ? "other" : "one");
        if (fault == "changed") detail["ItemId"]!["ChangeKey"] = "changed";
        if (fault == "time") detail["End"] = "2026-11-17T18:30:00Z";
        using var http = new HttpClient(new Handler((request, _) => Task.FromResult(
            request.Headers.GetValues("Action").Single() == "FindItem" ? FindReply([first]) :
            fault == "error" ? Reply(new JsonObject { ["ResponseCode"] = "ErrorAccessDenied" }) :
            DetailReply(fault == "missing" ? [] : [detail]))));
        await Assert.ThrowsAsync<NativeException>(() =>
            new NativeReader(http, new Session()).ExecuteAsync(Request(), default));
    }

    [Fact]
    public async Task ShouldPreserveUnknownOptionalMetadataAndValidatedEmptyWindows()
    {
        // Absence is not false: personal appointments and reduced-detail accounts can omit attendee data.
        var item = Item("one");
        foreach (var field in new[] { "Body", "IsCancelled", "IsAllDayEvent", "Organizer", "RequiredAttendees" })
            item.Remove(field);
        using var http = new HttpClient(new Handler((request, _) => Task.FromResult(
            request.Headers.GetValues("Action").Single() == "FindItem" ? FindReply([item]) : DetailReply([item]))));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(Request(), default);
        Assert.Null(result["events"]![0]!["isCancelled"]);
        Assert.False(result["events"]![0]!["attendeesAvailable"]!.GetValue<bool>());
        Assert.False(result["events"]![0]!["bodyAvailable"]!.GetValue<bool>());
        using var emptyHttp = new HttpClient(new Handler((_, _) => Task.FromResult(FindReply([]))));
        var empty = await new NativeReader(emptyHttp, new Session()).ExecuteAsync(Request(), default);
        Assert.Empty(empty["events"]!.AsArray());
        Assert.True(empty["windowComplete"]!.GetValue<bool>());
    }

    [Fact]
    public async Task ShouldMapPrivateSensitivityAndCategoriesOfEvents()
    {
        // Verifies event details ask for Sensitivity and Categories and map a private appointment's, because
        // consumers keep personal events out of work summaries; on failure inspect the GetItem shape.
        var item = Item("one", "Single");
        item["Sensitivity"] = "Private";
        item["Categories"] = new JsonArray("Personal");
        var plain = Item("two", "Single");
        plain["Sensitivity"] = "Normal";
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            if (request.Headers.GetValues("Action").Single() == "FindItem") return FindReply([item, plain]);
            var properties = JsonNode.Parse(await request.Content!.ReadAsStringAsync(ct))!["Body"]!["ItemShape"]!
                ["AdditionalProperties"]!.AsArray();
            Assert.Contains(properties, p => p!["FieldURI"]?.GetValue<string>() == "Sensitivity");
            Assert.Contains(properties, p => p!["FieldURI"]?.GetValue<string>() == "Categories");
            return DetailReply([item, plain]);
        }));
        var result = await new NativeReader(http, new Session()).ExecuteAsync(Request(), default);
        var events = result["events"]!.AsArray().ToDictionary(
            e => NativeIds.Decode(e!["id"]!.GetValue<string>(), Account, "event"));
        Assert.Equal("private", events["one"]!["sensitivity"]!.GetValue<string>());
        Assert.Equal("Personal", events["one"]!["categories"]![0]!.GetValue<string>());
        Assert.Null(events["two"]!["sensitivity"]);
        Assert.Null(events["two"]!["categories"]);
    }

    [Fact]
    public async Task ShouldCancelCalendarDetailReadsAndRejectAccountSwitches()
    {
        // Cancellation must reach the enrichment HTTP wait; mismatched bindings must issue no requests.
        using var http = new HttpClient(new Handler(async (request, ct) =>
        {
            if (request.Headers.GetValues("Action").Single() == "FindItem") return FindReply([Item("one")]);
            await Task.Delay(Timeout.Infinite, ct);
            return DetailReply([]);
        }));
        using var cancel = new CancellationTokenSource(TimeSpan.FromMilliseconds(100));
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            new NativeReader(http, new Session()).ExecuteAsync(Request(), cancel.Token));
        var input = Request();
        input.Account = Account with { ObjectId = "33333333-3333-3333-3333-333333333333" };
        Assert.Equal("NATIVE_ACCOUNT_MISMATCH", (await Assert.ThrowsAsync<NativeException>(() =>
            new NativeReader(http, new Session()).ExecuteAsync(input, default))).Code);
    }

    private static NativeRequest Request() => new()
    {
        Operation = "listCalendarEvents", Account = Account,
        StartDateTime = "2026-11-16T08:00:00Z", EndDateTime = "2026-11-23T08:00:00Z", MaxItems = 100
    };

    private static JsonObject Item(string id, string type = "Occurrence") => new()
    {
        ["__type"] = "CalendarItem:#Exchange",
        ["ItemId"] = new JsonObject { ["Id"] = id, ["ChangeKey"] = "fixture-change" },
        ["Start"] = "2026-11-17T17:00:00Z", ["End"] = "2026-11-17T18:00:00Z",
        ["Subject"] = "Synthetic calendar fixture", ["CalendarItemType"] = type, ["UID"] = "series-fixture",
        ["IsCancelled"] = false, ["IsAllDayEvent"] = false, ["IsMeeting"] = true,
        ["StartTimeZone"] = new JsonObject { ["Id"] = "Pacific Standard Time" },
        ["Organizer"] = new JsonObject { ["Mailbox"] = new JsonObject { ["EmailAddress"] = "organizer@example.test" } },
        ["RequiredAttendees"] = new JsonArray(new JsonObject
        {
            ["Mailbox"] = new JsonObject { ["Name"] = "Fixture", ["EmailAddress"] = "attendee@example.test" },
            ["ResponseType"] = "Accept"
        }),
        ["Body"] = new JsonObject { ["BodyType"] = "Text", ["Value"] = "Synthetic text" }
    };

    private static HttpResponseMessage FindReply(IEnumerable<JsonObject> items, bool more = false, int? total = null) =>
        Reply(new JsonObject { ["RootFolder"] = new JsonObject
        {
            ["Items"] = new JsonArray(items.Select(i => i.DeepClone()).ToArray()),
            ["IncludesLastItemInRange"] = !more, ["TotalItemsInView"] = total
        } });

    private static HttpResponseMessage DetailReply(IEnumerable<JsonObject> items) =>
        Reply(new JsonObject { ["Items"] = new JsonArray(items.Select(i => i.DeepClone()).ToArray()) });

    private static HttpResponseMessage Reply(JsonObject result)
    {
        result["ResponseCode"] ??= "NoError";
        return new(HttpStatusCode.OK) { Content = new StringContent(new JsonObject
        {
            ["Body"] = new JsonObject { ["ResponseMessages"] = new JsonObject { ["Items"] = new JsonArray(result) } }
        }.ToJsonString(), Encoding.UTF8, "application/json") };
    }

    private sealed class Handler(Func<HttpRequestMessage, CancellationToken, Task<HttpResponseMessage>> handle) : HttpMessageHandler
    {
        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken ct) => handle(request, ct);
    }

    private sealed class Session : INativeSession
    {
        public NativeAccountBinding Binding => Account;
        public Task<string> GetTokenAsync(bool renew, CancellationToken ct) => Task.FromResult("synthetic-token");
    }
}
