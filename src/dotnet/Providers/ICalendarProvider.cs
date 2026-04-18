using System.Text.Json;

namespace Microsoft.M365Tool.Cli.Providers;

/// <summary>
/// Abstraction for calendar operations.
///
/// WHY THIS INTERFACE: Same rationale as IMailProvider — allows the CLI to work with
/// either Graph API or COM Bridge without knowing which backend is active.
/// See IMailProvider.cs for the full design rationale.
/// </summary>
public interface ICalendarProvider
{
    /// <summary>Get today's events.</summary>
    Task<JsonElement?> GetTodayEventsAsync(string? timezone = null);

    /// <summary>Get this week's events.</summary>
    Task<JsonElement?> GetWeekEventsAsync(string? timezone = null);

    /// <summary>Get events in a date range.</summary>
    Task<JsonElement?> GetEventsInRangeAsync(
        string start, string end, string? timezone = null, int top = 50);

    /// <summary>Get a single event by ID.</summary>
    Task<JsonElement?> GetEventAsync(string eventId);

    /// <summary>List available calendars.</summary>
    Task<JsonElement?> ListCalendarsAsync();

    /// <summary>Create a new calendar event.</summary>
    Task<JsonElement?> CreateEventAsync(string eventDataJson);

    /// <summary>Delete a calendar event.</summary>
    Task DeleteEventAsync(string eventId);
}
