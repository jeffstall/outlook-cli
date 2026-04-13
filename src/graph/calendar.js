/**
 * Get today's events using calendarView.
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
 */
export async function getEventsInRange(client, options) {
  const { start, end, timezone } = options;
  const top = options.top || 50;

  const path = `${client.userPath}/calendarView?startDateTime=${encodeURIComponent(start)}&endDateTime=${encodeURIComponent(end)}&$top=${top}&$orderby=start/dateTime&$select=id,subject,start,end,location,organizer,attendees,isAllDay,isCancelled,showAs,importance`;

  const headers = {};
  if (timezone) {
    headers['Prefer'] = `outlook.timezone="${timezone}"`;
  }

  const response = await client.get(path, { headers });
  return response.value || [];
}

/**
 * Get a single event by ID.
 */
export async function getEvent(client, eventId) {
  return client.get(`${client.userPath}/events/${encodeURIComponent(eventId)}`);
}

/**
 * List all calendars.
 */
export async function listCalendars(client) {
  const response = await client.get(`${client.userPath}/calendars?$top=100`);
  return response.value || [];
}

/**
 * Create a calendar event.
 */
export async function createEvent(client, event) {
  return client.post(`${client.userPath}/events`, event);
}
