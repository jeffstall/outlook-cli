using System.Text.Json;
using Microsoft.M365Tool.Cli.Graph;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// ICalendarProvider implementation backed by Microsoft Graph API.
/// See GraphMailProvider.cs for the design rationale.
/// </summary>
public class GraphCalendarProvider : ICalendarProvider
{
    private readonly GraphClient _client;

    public GraphCalendarProvider(GraphClient client)
    {
        _client = client;
    }

    public Task<JsonElement?> GetTodayEventsAsync(string? timezone = null)
        => CalendarService.GetTodayEventsAsync(_client, timezone);

    public Task<JsonElement?> GetWeekEventsAsync(string? timezone = null)
        => CalendarService.GetWeekEventsAsync(_client, timezone);

    public Task<JsonElement?> GetEventsInRangeAsync(
        string start, string end, string? timezone = null, int top = 50)
        => CalendarService.GetEventsInRangeAsync(_client, start, end, timezone, top);

    public Task<JsonElement?> GetEventAsync(string eventId)
        => CalendarService.GetEventAsync(_client, eventId);

    public Task<JsonElement?> ListCalendarsAsync()
        => CalendarService.ListCalendarsAsync(_client);

    public Task<JsonElement?> CreateEventAsync(string eventDataJson)
        => CalendarService.CreateEventAsync(_client, eventDataJson);

    public Task DeleteEventAsync(string eventId)
        => CalendarService.DeleteEventAsync(_client, eventId);
}
