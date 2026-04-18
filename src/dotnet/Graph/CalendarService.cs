/// <summary>
/// Calendar Graph API wrappers.
///
/// IMPORTANT DISTINCTION: This module uses the /calendarView endpoint for listing
/// events, NOT /events. calendarView expands recurring events into individual
/// occurrences within the requested time window, which is what users expect when
/// asking "what's on my calendar today." The /events endpoint only returns the
/// master series, which would miss most recurring meetings.
///
/// All methods accept a <see cref="GraphClient"/> from GraphClient.CreateGraphClient().
/// Like MailService, the client exposes <see cref="GraphClient.UserPath"/> ("/me" or
/// "/users/{email}") enabling delegate calendar access with no code changes — the same
/// methods work for both own and shared calendars.
///
/// The Prefer header for timezone must be set manually so Graph returns event times
/// in the user's timezone rather than UTC.
/// </summary>

using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Graph;

public static class CalendarService
{
    /// <summary>Default $select fields for calendar events.</summary>
    private const string EventFields =
        "id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,showAs,importance";

    /// <summary>
    /// Get today's events using calendarView.
    ///
    /// Computes midnight-to-midnight in local time, then delegates to GetEventsInRangeAsync.
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="timezone">IANA timezone name (e.g., "America/New_York"). Defaults to local timezone.</param>
    public static async Task<JsonElement?> GetTodayEventsAsync(
        GraphClient client, string? timezone = null)
    {
        var tz = timezone ?? TimeZoneInfo.Local.Id;
        var now = DateTime.Now;
        var startOfDay = new DateTime(now.Year, now.Month, now.Day, 0, 0, 0, DateTimeKind.Local);
        var endOfDay = startOfDay.AddDays(1);

        return await GetEventsInRangeAsync(client,
            startOfDay.ToUniversalTime().ToString("o"),
            endOfDay.ToUniversalTime().ToString("o"),
            tz);
    }

    /// <summary>
    /// Get this week's events using calendarView.
    ///
    /// Week starts on Sunday (DayOfWeek.Sunday = 0). Computes the enclosing Sun–Sat range.
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="timezone">IANA timezone name. Defaults to local timezone.</param>
    public static async Task<JsonElement?> GetWeekEventsAsync(
        GraphClient client, string? timezone = null)
    {
        var tz = timezone ?? TimeZoneInfo.Local.Id;
        var now = DateTime.Now;
        var dayOfWeek = (int)now.DayOfWeek;
        var startOfWeek = new DateTime(now.Year, now.Month, now.Day, 0, 0, 0, DateTimeKind.Local)
            .AddDays(-dayOfWeek);
        var endOfWeek = startOfWeek.AddDays(7);

        return await GetEventsInRangeAsync(client,
            startOfWeek.ToUniversalTime().ToString("o"),
            endOfWeek.ToUniversalTime().ToString("o"),
            tz);
    }

    /// <summary>
    /// Get events in a date range using calendarView.
    ///
    /// Graph endpoint: GET {userPath}/calendarView?startDateTime=...&amp;endDateTime=...
    ///
    /// Key details:
    /// - calendarView requires both startDateTime and endDateTime (unlike /events)
    /// - $orderby=start/dateTime sorts chronologically
    /// - The Prefer header with outlook.timezone tells Graph to return start/end times
    ///   in the user's timezone rather than UTC
    /// - $top=50 is generous; most users have &lt;50 events in a single time range
    /// </summary>
    /// <param name="client">Graph API client.</param>
    /// <param name="start">Start date/time in ISO 8601 format.</param>
    /// <param name="end">End date/time in ISO 8601 format.</param>
    /// <param name="timezone">IANA timezone for result formatting.</param>
    /// <param name="top">Maximum events to return (default: 50).</param>
    public static async Task<JsonElement?> GetEventsInRangeAsync(
        GraphClient client, string start, string end, string? timezone = null, int top = 50)
    {
        var path = $"{client.UserPath}/calendarView" +
                   $"?startDateTime={Uri.EscapeDataString(start)}" +
                   $"&endDateTime={Uri.EscapeDataString(end)}" +
                   $"&$top={top}&$orderby=start/dateTime&$select={EventFields}";

        Dictionary<string, string>? headers = null;
        if (!string.IsNullOrEmpty(timezone))
        {
            // Prefer header tells Graph to return event times in this timezone
            // instead of UTC — critical for correct CLI display.
            headers = new() { ["Prefer"] = $"outlook.timezone=\"{timezone}\"" };
        }

        var response = await client.GetAsync(path, headers);
        return GetValue(response);
    }

    /// <summary>
    /// Get a single event by ID.
    ///
    /// Graph endpoint: GET {userPath}/events/{id}
    /// Uses /events (not /calendarView) because we have a specific ID, not a time range.
    /// </summary>
    public static async Task<JsonElement?> GetEventAsync(GraphClient client, string eventId)
    {
        return await client.GetAsync($"{client.UserPath}/events/{Uri.EscapeDataString(eventId)}");
    }

    /// <summary>
    /// List all calendars (not events — the calendar containers themselves).
    ///
    /// Graph endpoint: GET {userPath}/calendars
    /// </summary>
    public static async Task<JsonElement?> ListCalendarsAsync(GraphClient client)
    {
        var response = await client.GetAsync($"{client.UserPath}/calendars?$top=100");
        return GetValue(response);
    }

    /// <summary>
    /// Create a calendar event.
    ///
    /// Graph endpoint: POST {userPath}/events
    /// The event object should include subject, start, end, and optionally
    /// attendees, location, body. Timezone is specified per start/end object
    /// (e.g., { dateTime: "...", timeZone: "America/New_York" }).
    /// </summary>
    public static async Task<JsonElement?> CreateEventAsync(GraphClient client, string eventDataJson)
    {
        return await client.PostAsync($"{client.UserPath}/events", eventDataJson);
    }

    /// <summary>
    /// Delete a calendar event.
    ///
    /// Graph endpoint: DELETE {userPath}/events/{id}
    /// This permanently removes the event (no soft-delete to trash like mail).
    /// </summary>
    public static async Task DeleteEventAsync(GraphClient client, string eventId)
    {
        await client.DeleteAsync($"{client.UserPath}/events/{Uri.EscapeDataString(eventId)}");
    }

    /// <summary>Extract the "value" property from a Graph API response, or return the whole response.</summary>
    private static JsonElement? GetValue(JsonElement? response)
    {
        if (response?.ValueKind == JsonValueKind.Object &&
            response.Value.TryGetProperty("value", out var value))
            return value;
        return response;
    }
}
