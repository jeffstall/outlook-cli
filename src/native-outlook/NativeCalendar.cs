using System.Globalization;
using System.Text.Json;
using System.Text.Json.Nodes;
using Microsoft.M365Tool.Native.Contracts;

namespace Microsoft.M365Tool.Native.Outlook;

internal static class NativeCalendar
{
    internal const int BodyPreviewLimit = 2000;

    public static void ValidateRequest(NativeRequest request)
    {
        var start = ParseDate(request.StartDateTime);
        var end = ParseDate(request.EndDateTime);

        // CalendarView has no safe offset cursor. Require a finite window and reject mail/delegate hints
        // rather than silently ignoring them or opening calendars beyond the bound user's default one.
        if (start is null || end is null || end <= start || end - start > TimeSpan.FromDays(7) ||
            request.MaxItems is null or < 1 or > 100 || request.Folder is not null ||
            request.ItemId is not null || request.Skip != 0 || request.Top != 25 ||
            request.UnreadOnly || request.Plain)
            throw new NativeException("NATIVE_CALENDAR_WINDOW",
                "Use listCalendarEvents with explicit ISO-8601 startDateTime/endDateTime offsets, a positive window of at most 168 hours and maxItems 1-100. Omit mail, folder and paging options; only your default calendar is supported.");
    }

    public static DateTimeOffset? ParseDate(string? value)
    {
        if (value is null || value.Length is < 20 or > 40 ||
            (!value.EndsWith('Z') && !(value[^6] is '+' or '-' && value[^3] == ':'))) return null;
        return DateTimeOffset.TryParseExact(value,
            ["yyyy-MM-dd'T'HH:mm:ssK", "yyyy-MM-dd'T'HH:mm:ss.FFFFFFFK"],
            CultureInfo.InvariantCulture, DateTimeStyles.None, out var result) ? result : null;
    }

    public static (DateTimeOffset Start, DateTimeOffset End) ValidateEvent(JsonElement item,
        DateTimeOffset windowStart, DateTimeOffset windowEnd)
    {
        var start = ParseDate(item.Text("Start"));
        var end = ParseDate(item.Text("End"));
        if (item.Text("__type") != "CalendarItem:#Exchange" ||
            item.Object("ItemId").Text("Id").Length == 0 ||
            item.Text("CalendarItemType") is not ("Single" or "Occurrence" or "Exception") ||
            start is null || end is null || end < start || start >= windowEnd || end < windowStart)
            throw new NativeException("NATIVE_CALENDAR_PROTOCOL",
                "Exchange returned an invalid or unexpanded calendar window. Retry a smaller window; no partial events are reported.");
        return (start.Value, end.Value);
    }
}

internal sealed partial class NativeReader
{
    private async Task<JsonObject> ListCalendarEventsAsync(NativeRequest request, CancellationToken ct)
    {
        var start = NativeCalendar.ParseDate(request.StartDateTime)!.Value;
        var end = NativeCalendar.ParseDate(request.EndDateTime)!.Value;
        var result = await ReadAsync("FindItem", new JsonObject
        {
            ["__type"] = "FindItemRequest:#Exchange",
            ["ItemShape"] = Shape("ItemResponseShape", "Default"),
            ["ParentFolderIds"] = new JsonArray(Id("DistinguishedFolderId", "calendar")),
            ["Traversal"] = "Shallow",
            ["Paging"] = new JsonObject
            {
                ["__type"] = "CalendarPageView:#Exchange",
                ["StartDate"] = start.ToUniversalTime().ToString("O"),
                ["EndDate"] = end.ToUniversalTime().ToString("O"),
                ["MaxEntriesReturned"] = request.MaxItems!.Value
            }
        }, ct);
        var root = result.Object("RootFolder");
        var more = !IsLastPage(root);
        if (root.Object("Items").ValueKind != JsonValueKind.Array)
            throw new NativeException("NATIVE_CALENDAR_PROTOCOL",
                "Exchange omitted the calendar result array. Retry with a supported module; this is not an empty calendar.");
        var items = root.Object("Items").Items().ToArray();
        if (items.Length > request.MaxItems!.Value)
            throw new NativeException("NATIVE_CALENDAR_LIMIT",
                "Exchange exceeded maxItems. Retry a smaller calendar window; no oversized result is returned.");
        var expected = new Dictionary<string, JsonElement>(StringComparer.Ordinal);
        foreach (var item in items)
        {
            NativeCalendar.ValidateEvent(item, start, end);
            if (!expected.TryAdd(item.Object("ItemId").Text("Id"), item))
                throw new NativeException("NATIVE_CALENDAR_PROTOCOL",
                    "Exchange repeated an event ID in this calendar window. Retry the bounded read.");
        }
        var events = new List<JsonObject>(items.Length);
        if ((more && items.Length == 0) ||
            (!more && root.Number("TotalItemsInView") is long total && total != items.Length))
            throw new NativeException("NATIVE_CALENDAR_PROTOCOL",
                "Exchange returned inconsistent calendar coverage. Retry the bounded window; no completeness claim is available.");

        // FindItem expands recurrence but omits attendees/cancellation metadata. Read only its returned
        // occurrence IDs in small GetItem batches, never a master ID or caller-supplied calendar item.
        foreach (var batch in items.Chunk(25))
        {
            var shape = Shape("ItemResponseShape", "IdOnly", ["Subject", "Start", "End", "CalendarItemType",
                "IsCancelled", "IsAllDayEvent", "IsMeeting", "Organizer", "RequiredAttendees",
                "OptionalAttendees", "Resources", "Location", "StartTimeZone", "EndTimeZone", "UID",
                "WebClientReadFormQueryString", "Body", .. NativeHints.EventFields]);
            shape["BodyType"] = "Text";
            var details = await ReadAsync("GetItem", new JsonObject
            {
                ["__type"] = "GetItemRequest:#Exchange", ["ItemShape"] = shape,
                ["ItemIds"] = new JsonArray(batch.Select(i =>
                    (JsonNode)Id("ItemId", i.Object("ItemId").Text("Id"))).ToArray())
            }, ct, allowMultiple: true);
            var pending = batch.Select(i => i.Object("ItemId").Text("Id")).ToHashSet(StringComparer.Ordinal);
            foreach (var item in details.Items())
            {
                var id = item.Object("ItemId").Text("Id");
                if (!pending.Remove(id))
                    throw CalendarChanged();
                var observed = NativeCalendar.ValidateEvent(item, start, end);
                var original = expected[id];
                var previous = NativeCalendar.ValidateEvent(original, start, end);
                if (observed != previous || item.Text("CalendarItemType") != original.Text("CalendarItemType") ||
                    item.Object("ItemId").Text("ChangeKey") != original.Object("ItemId").Text("ChangeKey"))
                    throw CalendarChanged();
                events.Add(MapCalendarEvent(item));
            }
            if (pending.Count != 0) throw CalendarChanged();
        }
        var notes = new JsonArray(
            "Default calendar only; deleted occurrences and meeting invitations outside this calendar are not included.",
            "Concurrent changes are not a snapshot; missing optional metadata is unknown, not false or empty.");
        if (more)
            notes.Add((JsonNode)"Window truncated; use smaller non-overlapping windows and deduplicate event IDs. No continuation is supported.");
        return new JsonObject
        {
            ["events"] = new JsonArray(events.OrderBy(e => e["startDateTime"]!.GetValue<string>(), StringComparer.Ordinal)
                .ThenBy(e => e["id"]!.GetValue<string>(), StringComparer.Ordinal).Cast<JsonNode>().ToArray()),
            ["startDateTime"] = start.ToUniversalTime().ToString("O"),
            ["endDateTime"] = end.ToUniversalTime().ToString("O"),
            ["calendar"] = "default", ["hasMore"] = more, ["windowComplete"] = !more,
            ["recurrenceExpanded"] = true, ["totalItemsInView"] = root.Number("TotalItemsInView"),
            ["coverageNotes"] = notes
        };
    }

    private static NativeException CalendarChanged() => new("NATIVE_CALENDAR_CHANGED",
        "Calendar items changed or were omitted during detail reads. Retry the bounded window; no mixed or partial result is reported.");

    private JsonObject MapCalendarEvent(JsonElement item)
    {
        var body = item.Object("Body");
        if (body.ValueKind == JsonValueKind.Object &&
            (body.Text("BodyType") != "Text" || body.Object("Value").ValueKind != JsonValueKind.String))
            throw new NativeException("NATIVE_CALENDAR_PROTOCOL",
                "Exchange returned an unexpected calendar body format. Retry without treating it as a plain-text preview.");
        var text = body.Text("Value");
        var attendees = new JsonArray();
        foreach (var (field, type) in new[] { ("RequiredAttendees", "required"),
            ("OptionalAttendees", "optional"), ("Resources", "resource") })
            foreach (var attendee in item.Object(field).Items())
            {
                var address = Address(attendee);
                if (address is null) continue;
                address["type"] = type;
                address["response"] = attendee.TextOrNull("ResponseType");
                attendees.Add(address);
            }
        var eventType = item.Text("CalendarItemType") switch
        {
            "Single" => "singleInstance", "Occurrence" => "occurrence", _ => "exception"
        };
        var result = new JsonObject
        {
            ["id"] = NativeIds.Encode(item.Object("ItemId").Text("Id"), session.Binding, "event"),
            ["changeKey"] = item.Object("ItemId").Text("ChangeKey"), ["subject"] = item.Text("Subject"),
            ["startDateTime"] = NativeCalendar.ParseDate(item.Text("Start"))!.Value.ToUniversalTime().ToString("O"),
            ["endDateTime"] = NativeCalendar.ParseDate(item.Text("End"))!.Value.ToUniversalTime().ToString("O"),
            ["startTimeZone"] = item.Object("StartTimeZone").TextOrNull("Id"),
            ["endTimeZone"] = item.Object("EndTimeZone").TextOrNull("Id"),
            ["organizer"] = Address(item.Object("Organizer")), ["attendees"] = attendees,
            ["attendeesAvailable"] = item.Object("RequiredAttendees").ValueKind == JsonValueKind.Array ||
                item.Object("OptionalAttendees").ValueKind == JsonValueKind.Array ||
                item.Object("Resources").ValueKind == JsonValueKind.Array,
            ["isCancelled"] = item.Boolean("IsCancelled"), ["isAllDay"] = item.Boolean("IsAllDayEvent"),
            ["isMeeting"] = item.Boolean("IsMeeting"), ["type"] = eventType,
            ["isSeriesInstance"] = eventType != "singleInstance", ["iCalUId"] = item.TextOrNull("UID"),
            ["location"] = item.TextOrNull("Location"),
            ["bodyAvailable"] = body.ValueKind == JsonValueKind.Object,
            ["bodyPreview"] = text[..Math.Min(text.Length, NativeCalendar.BodyPreviewLimit)],
            ["bodyPreviewTruncated"] = text.Length > NativeCalendar.BodyPreviewLimit,
            ["onlineMeetingUrls"] = CalendarMeetingUrls(text)
        };
        var link = item.Text("WebClientReadFormQueryString");
        if (link.Length > 0 && Uri.TryCreate(new Uri("https://outlook.office.com/owa/"), link, out var uri) &&
            uri.Scheme == "https" && uri.IsDefaultPort && uri.UserInfo.Length == 0 &&
            uri.Host is "outlook.office.com" or "outlook.office365.com" or "outlook.cloud.microsoft")
            result["webLink"] = uri.AbsoluteUri;

        // WHY: a private appointment or a personal category marks an event as not work; the keys appear only for
        // a non-Normal sensitivity or at least one category, so other events keep their previous JSON shape.
        NativeHints.Apply(item, result);
        return result;
    }

    private static JsonArray CalendarMeetingUrls(string text)
    {
        // These are evidence links extracted from the text body, not independently verified meetings.
        // Keep only bounded HTTPS Teams links and never navigate them or return arbitrary URI schemes.
        var links = new HashSet<string>(StringComparer.Ordinal);
        foreach (var word in text.Split([' ', '\r', '\n', '\t', '<', '>', '"', '\''],
            StringSplitOptions.RemoveEmptyEntries))
        {
            var candidate = word.TrimEnd('.', ',', ';', ')', ']');
            if (candidate.Length > 4096 || !Uri.TryCreate(candidate, UriKind.Absolute, out var uri) ||
                uri.Scheme != "https" || !uri.IsDefaultPort || uri.UserInfo.Length != 0 ||
                uri.Host is not ("teams.microsoft.com" or "teams.live.com" or "teams.cloud.microsoft"))
                continue;
            if (!uri.AbsolutePath.StartsWith("/l/meetup-join/", StringComparison.OrdinalIgnoreCase) &&
                !uri.AbsolutePath.StartsWith("/meet/", StringComparison.OrdinalIgnoreCase)) continue;
            links.Add(uri.AbsoluteUri);
            if (links.Count == 5) break;
        }
        return new JsonArray(links.Select(l => (JsonNode)l).ToArray());
    }
}
