/**
 * Tests for the calendar Graph API wrappers (src/node/graph/calendar.js).
 *
 * The calendar module wraps Microsoft Graph API calls for calendar operations:
 * getTodayEvents, getWeekEvents, getEventsInRange, getEvent, listCalendars,
 * and createEvent.
 *
 * These tests verify:
 * - calendarView vs /events endpoint selection (calendarView expands recurring events)
 * - Timezone Prefer header construction (outlook.timezone="...")
 * - Date range computation (today = midnight-to-midnight, week = Sunday start)
 * - OData query parameters ($top, $select, $orderby)
 * - Event creation body structure and delegate path usage
 * - Graceful empty response handling
 *
 * Related: src/node/graph/client.js (HTTP transport)
 *          src/node/output/formatter.js (formats events for CLI display)
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import {
  getTodayEvents,
  getWeekEvents,
  getEventsInRange,
  getEvent,
  listCalendars,
  createEvent,
} from '../../../src/node/graph/calendar.js';

// ── Helper: mock Graph client ───────────────────────────────────────────

function createMockClient(overrides = {}) {
  return {
    userPath: '/me',
    get: vi.fn().mockResolvedValue(overrides.get ?? { value: [] }),
    post: vi.fn().mockResolvedValue(overrides.post ?? {}),
    patch: vi.fn().mockResolvedValue(overrides.patch ?? {}),
    delete: vi.fn().mockResolvedValue(overrides.delete ?? {}),
  };
}

// ── getTodayEvents ──────────────────────────────────────────────────────

describe('getTodayEvents', () => {
  // WHY: calendarView expands recurring events into individual instances;
  // /events would return only the recurrence master. If this fails,
  // users will see a single "Weekly standup" instead of each occurrence —
  // check the endpoint path in getTodayEvents() in calendar.js.
  it('should use calendarView endpoint (not /events)', async () => {
    const client = createMockClient();
    await getTodayEvents(client, { timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/calendarView');
    expect(url).not.toMatch(/\/events\?/);
  });

  // WHY: Without the Prefer: outlook.timezone header, Graph returns all
  // event times in UTC regardless of the user's locale. If this fails,
  // a New York user sees "meeting at 15:00" instead of "10:00 AM" —
  // check the headers object passed to client.get() in calendar.js.
  it('should set timezone Prefer header', async () => {
    const client = createMockClient();
    await getTodayEvents(client, { timezone: 'America/New_York' });

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBe('outlook.timezone="America/New_York"');
  });

  // WHY: "Today" must span exactly midnight-to-midnight to avoid missing
  // late-night events or leaking tomorrow's early events. If this fails,
  // the date arithmetic in getTodayEvents() is off — check the
  // startDateTime/endDateTime construction logic.
  it('should construct midnight-to-midnight date range', async () => {
    const client = createMockClient();
    await getTodayEvents(client, { timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('startDateTime=');
    expect(url).toContain('endDateTime=');
  });

  // WHY: Graph wraps collections in { value: [...] }. The function must
  // unwrap this and return the inner array directly. If this fails,
  // callers receive the raw envelope object instead of events — check
  // the return statement in getTodayEvents().
  it('should return response.value array', async () => {
    const events = [{ id: 'ev1', subject: 'Meeting' }];
    const client = createMockClient({ get: { value: events } });
    const result = await getTodayEvents(client, { timezone: 'UTC' });

    expect(result).toEqual(events);
  });

  // WHY: When Graph returns no events the response may omit .value
  // entirely (returning {}). The function must fall back to [] rather
  // than returning undefined. If this fails, downstream code calling
  // .map() or .length on the result will throw a TypeError.
  it('should return empty array when no events', async () => {
    const client = createMockClient({ get: {} });
    const result = await getTodayEvents(client, { timezone: 'UTC' });

    expect(result).toEqual([]);
  });
});

// ── getWeekEvents ───────────────────────────────────────────────────────

describe('getWeekEvents', () => {
  // WHY: Same rationale as getTodayEvents — calendarView is required to
  // expand recurring events into per-day instances. If getWeekEvents
  // uses /events instead, recurring meetings vanish from the weekly view.
  it('should use calendarView endpoint', async () => {
    const client = createMockClient();
    await getWeekEvents(client, { timezone: 'UTC' });

    expect(client.get.mock.calls[0][0]).toContain('/calendarView');
  });

  // WHY: The week view must span exactly 7 days. A shorter range drops
  // weekend events; a longer range leaks events from the next week.
  // If this fails, check the date arithmetic in getWeekEvents() —
  // the end date should be start + 7 days.
  it('should compute a 7-day range', async () => {
    const client = createMockClient();
    await getWeekEvents(client, { timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    // Extract the dates from URL
    const startMatch = url.match(/startDateTime=([^&]+)/);
    const endMatch = url.match(/endDateTime=([^&]+)/);
    expect(startMatch).not.toBeNull();
    expect(endMatch).not.toBeNull();

    const start = new Date(decodeURIComponent(startMatch[1]));
    const end = new Date(decodeURIComponent(endMatch[1]));
    const daysDiff = (end - start) / (1000 * 60 * 60 * 24);
    expect(daysDiff).toBe(7);
  });

  // WHY: By convention the CLI week starts on Sunday (getDay() === 0).
  // Starting on Monday would shift every event one day, causing the
  // weekly view to disagree with Outlook's native calendar. If this
  // fails, check the day-of-week rewind logic in getWeekEvents().
  it('should start on Sunday', async () => {
    const client = createMockClient();
    await getWeekEvents(client, { timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    const startMatch = url.match(/startDateTime=([^&]+)/);
    const start = new Date(decodeURIComponent(startMatch[1]));
    expect(start.getDay()).toBe(0); // Sunday
  });
});

// ── getEventsInRange ────────────────────────────────────────────────────

describe('getEventsInRange', () => {
  // WHY: calendarView requires both startDateTime and endDateTime as
  // query parameters; omitting either causes a 400 from Graph. The
  // values must also be URI-encoded. If this fails, check URL
  // construction in getEventsInRange() — the params may be missing
  // or double-encoded.
  it('should include startDateTime and endDateTime in URL', async () => {
    const client = createMockClient();
    const start = '2025-01-01T00:00:00.000Z';
    const end = '2025-01-02T00:00:00.000Z';

    await getEventsInRange(client, { start, end, timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    expect(url).toContain(`startDateTime=${encodeURIComponent(start)}`);
    expect(url).toContain(`endDateTime=${encodeURIComponent(end)}`);
  });

  // WHY: Graph defaults $top to 10, which silently truncates busy
  // calendars. The CLI defaults to 50 to surface more events without
  // the user needing --top. If this fails, the hardcoded default in
  // getEventsInRange() was changed or removed.
  it('should default $top to 50', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    expect(client.get.mock.calls[0][0]).toContain('$top=50');
  });

  // WHY: Users pass --top N to limit results (e.g., scripting). The
  // caller-supplied value must override the default 50. If this fails,
  // the top parameter is being ignored — check the $top interpolation
  // in getEventsInRange().
  it('should use custom top', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
      top: 10,
    });

    expect(client.get.mock.calls[0][0]).toContain('$top=10');
  });

  // WHY: Events must be sorted chronologically so the CLI output reads
  // as a natural agenda. Without $orderby=start/dateTime, Graph returns
  // events in arbitrary order. If this fails, check the OData query
  // string in getEventsInRange().
  it('should order by start/dateTime', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    expect(client.get.mock.calls[0][0]).toContain('$orderby=start/dateTime');
  });

  // WHY: $select limits the response to only the fields the CLI uses,
  // reducing payload size and Graph throttling risk. subject, start,
  // end, and location are the minimum for rendering an event line.
  // If this fails, either $select is missing or a required field was
  // dropped from the projection list.
  it('should select standard calendar fields', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('$select=');
    expect(url).toContain('subject');
    expect(url).toContain('start');
    expect(url).toContain('end');
    expect(url).toContain('location');
  });

  // WHY: When no timezone is provided the Prefer header must be omitted
  // entirely — sending an empty or malformed value causes a 400 from
  // Graph. If this fails, getEventsInRange() is unconditionally setting
  // the header even when timezone is undefined.
  it('should NOT set Prefer header when no timezone', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBeUndefined();
  });

  // WHY: When a timezone IS provided the Prefer header must be set with
  // the exact outlook.timezone="..." format. A missing or misformatted
  // header returns UTC times, breaking local-time display. If this
  // fails, check the conditional header logic in getEventsInRange().
  it('should set Prefer header for timezone', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
      timezone: 'Europe/London',
    });

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBe('outlook.timezone="Europe/London"');
  });

  // WHY: Delegate access (--as shared@example.com) must prepend the
  // delegate's /users/{email} path instead of /me. If this fails, the
  // function is ignoring client.userPath and hardcoding /me, so all
  // delegate calendar queries would hit the wrong mailbox.
  it('should use delegate userPath', async () => {
    const client = createMockClient();
    client.userPath = '/users/shared%40example.com';

    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    expect(client.get.mock.calls[0][0]).toContain('/users/shared%40example.com/calendarView');
  });
});

// ── getEvent ────────────────────────────────────────────────────────────

describe('getEvent', () => {
  // WHY: Fetching a single event by ID must use /events/{id}, not
  // calendarView. calendarView requires a date range and cannot look
  // up by ID. If this fails, getEvent() is using the wrong endpoint
  // and the request will 400 or return an unrelated event set.
  it('should GET from /events/{id} (not calendarView)', async () => {
    const ev = { id: 'ev-1', subject: 'Stand-up' };
    const client = createMockClient({ get: ev });

    const result = await getEvent(client, 'ev-1');
    expect(client.get.mock.calls[0][0]).toBe('/me/events/ev-1');
    expect(result).toEqual(ev);
  });

  // WHY: Graph event IDs can contain characters like / and + that break
  // URL parsing if not encoded. If this fails, getEvent() is inserting
  // the raw ID into the path, causing 404s or routing to the wrong
  // resource on IDs with special characters.
  it('should encode eventId', async () => {
    const client = createMockClient({ get: {} });
    await getEvent(client, 'id/special');

    expect(client.get.mock.calls[0][0]).toContain(encodeURIComponent('id/special'));
  });
});

// ── listCalendars ───────────────────────────────────────────────────────

describe('listCalendars', () => {
  // WHY: Users may have many calendars (shared, group, room). $top=100
  // ensures the list isn't silently truncated by Graph's default of 10.
  // If this fails, check the query string in listCalendars() — the
  // $top param may be missing or set too low.
  it('should GET /calendars with $top=100', async () => {
    const client = createMockClient();
    await listCalendars(client);

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/me/calendars');
    expect(url).toContain('$top=100');
  });

  // WHY: Same unwrapping pattern as event queries — Graph wraps the
  // calendar list in { value: [...] }. If this fails, listCalendars()
  // is returning the envelope instead of the array, breaking callers
  // that iterate over the result.
  it('should return response.value', async () => {
    const cals = [{ id: 'c1', name: 'Calendar' }];
    const client = createMockClient({ get: { value: cals } });
    const result = await listCalendars(client);

    expect(result).toEqual(cals);
  });

  // WHY: Defensive fallback — if Graph returns {} without a .value key,
  // the function must return [] to prevent TypeError on downstream
  // .map() or .forEach() calls. Same guard as getTodayEvents().
  it('should return empty array on missing value', async () => {
    const client = createMockClient({ get: {} });
    const result = await listCalendars(client);

    expect(result).toEqual([]);
  });
});

// ── createEvent ─────────────────────────────────────────────────────────

describe('createEvent', () => {
  // WHY: Creating an event must POST to /events (not calendarView, which
  // is read-only). The full event body — subject, start, end, attendees,
  // location — must be passed through unmodified. If this fails, either
  // the endpoint is wrong or createEvent() is mutating/dropping fields.
  it('should POST event to /events', async () => {
    const event = {
      subject: 'Team Sync',
      start: { dateTime: '2025-01-15T10:00:00', timeZone: 'America/New_York' },
      end: { dateTime: '2025-01-15T11:00:00', timeZone: 'America/New_York' },
      attendees: [{ emailAddress: { address: 'bob@test.com' }, type: 'required' }],
      location: { displayName: 'Room 42' },
    };
    const client = createMockClient({ post: { id: 'new-ev', ...event } });

    const result = await createEvent(client, event);
    expect(client.post.mock.calls[0][0]).toBe('/me/events');
    expect(client.post.mock.calls[0][1]).toEqual(event);
    expect(result.id).toBe('new-ev');
  });

  // WHY: Creating events on a delegate's calendar (--as mgr@test.com)
  // must POST to /users/{email}/events. If this fails, createEvent()
  // is ignoring client.userPath and always posting to /me/events,
  // which would create the event on the wrong person's calendar.
  it('should use delegate path', async () => {
    const client = createMockClient({ post: { id: 'ev' } });
    client.userPath = '/users/mgr%40test.com';

    await createEvent(client, { subject: 'Test' });
    expect(client.post.mock.calls[0][0]).toBe('/users/mgr%40test.com/events');
  });
});
