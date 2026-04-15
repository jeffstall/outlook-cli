/**
 * Calendar Graph API wrappers.
 *
 * IMPORTANT DISTINCTION: This module uses the /calendarView endpoint for listing
 * events, NOT /events. calendarView expands recurring events into individual
 * occurrences within the requested time window, which is what users expect when
 * asking "what's on my calendar today." The /events endpoint only returns the
 * master series, which would miss most recurring meetings.
 *
 * All functions accept a `client` from graph/client.js. Like mail.js, the client
 * exposes `client.userPath` ("/me" or "/users/{email}") enabling delegate calendar
 * access with no code changes — the same functions work for both own and shared calendars.
 *
 * C# PORT NOTE: The Microsoft.Graph SDK has CalendarView as a navigation property.
 * The Prefer header for timezone must be set manually in both JS and C#.
 */

/**
 * Get today's events using calendarView.
 *
 * Computes midnight-to-midnight in local time, then delegates to getEventsInRange.
 */
export async function getTodayEvents(client, options = {}) {
  const tz = options.timezone || Intl.DateTimeFormat().resolvedOptions().timeZone;
  const now = new Date();
  const startOfDay = new Date(now.getFullYear(), now.getMonth(), now.getDate());
  const endOfDay = new Date(now.getFullYear(), now.getMonth(), now.getDate() + 1);

  return getEventsInRange(client, {
    start: startOfDay.toISOString(),
    end: endOfDay.toISOString(),
    timezone: tz,
  });
}

/**
 * Get this week's events using calendarView.
 *
 * Week starts on Sunday (getDay() === 0). Computes the enclosing Sun–Sat range.
 */
export async function getWeekEvents(client, options = {}) {
  const tz = options.timezone || Intl.DateTimeFormat().resolvedOptions().timeZone;
  const now = new Date();
  const dayOfWeek = now.getDay();
  const startOfWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() - dayOfWeek);
  const endOfWeek = new Date(now.getFullYear(), now.getMonth(), now.getDate() + (7 - dayOfWeek));

  return getEventsInRange(client, {
    start: startOfWeek.toISOString(),
    end: endOfWeek.toISOString(),
    timezone: tz,
  });
}

/**
 * Get events in a date range using calendarView.
 *
 * Graph endpoint: GET {userPath}/calendarView?startDateTime=...&endDateTime=...
 *
 * Key details:
 * - calendarView requires both startDateTime and endDateTime (unlike /events)
 * - $orderby=start/dateTime sorts chronologically
 * - The Prefer header with outlook.timezone tells Graph to return start/end times
 *   in the user's timezone rather than UTC. Without this, all times are UTC and
 *   the CLI would need to convert them locally.
 * - $top=50 is generous; most users have < 50 events in a single time range
 */
export async function getEventsInRange(client, options) {
  const { start, end, timezone } = options;
  const top = options.top || 50;

  const path = `${client.userPath}/calendarView?startDateTime=${encodeURIComponent(start)}&endDateTime=${encodeURIComponent(end)}&$top=${top}&$orderby=start/dateTime&$select=id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,showAs,importance`;

  const headers = {};
  if (timezone) {
    // Prefer header tells Graph to return event times in this timezone
    // instead of UTC — critical for correct CLI display.
    headers['Prefer'] = `outlook.timezone="${timezone}"`;
  }

  const response = await client.get(path, { headers });
  return response.value || [];
}

/**
 * Get a single event by ID.
 *
 * Graph endpoint: GET {userPath}/events/{id}
 * Uses /events (not /calendarView) because we have a specific ID, not a time range.
 */
export async function getEvent(client, eventId) {
  return client.get(`${client.userPath}/events/${encodeURIComponent(eventId)}`);
}

/**
 * List all calendars (not events — the calendar containers themselves).
 *
 * Graph endpoint: GET {userPath}/calendars
 */
export async function listCalendars(client) {
  const response = await client.get(`${client.userPath}/calendars?$top=100`);
  return response.value || [];
}

/**
 * Create a calendar event.
 *
 * Graph endpoint: POST {userPath}/events
 * The event object should include subject, start, end, and optionally
 * attendees, location, body. Timezone is specified per start/end object
 * (e.g. { dateTime: "...", timeZone: "America/New_York" }).
 */
export async function createEvent(client, event) {
  return client.post(`${client.userPath}/events`, event);
}

/**
 * Delete a calendar event.
 *
 * Graph endpoint: DELETE {userPath}/events/{id}
 * This permanently removes the event (no soft-delete to trash like mail).
 */
export async function deleteEvent(client, eventId) {
  await client.delete(`${client.userPath}/events/${encodeURIComponent(eventId)}`);
  return { success: true, eventId, deleted: true };
}
