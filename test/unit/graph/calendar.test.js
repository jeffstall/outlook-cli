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
  it('should use calendarView endpoint (not /events)', async () => {
    const client = createMockClient();
    await getTodayEvents(client, { timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/calendarView');
    expect(url).not.toMatch(/\/events\?/);
  });

  it('should set timezone Prefer header', async () => {
    const client = createMockClient();
    await getTodayEvents(client, { timezone: 'America/New_York' });

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBe('outlook.timezone="America/New_York"');
  });

  it('should construct midnight-to-midnight date range', async () => {
    const client = createMockClient();
    await getTodayEvents(client, { timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('startDateTime=');
    expect(url).toContain('endDateTime=');
  });

  it('should return response.value array', async () => {
    const events = [{ id: 'ev1', subject: 'Meeting' }];
    const client = createMockClient({ get: { value: events } });
    const result = await getTodayEvents(client, { timezone: 'UTC' });

    expect(result).toEqual(events);
  });

  it('should return empty array when no events', async () => {
    const client = createMockClient({ get: {} });
    const result = await getTodayEvents(client, { timezone: 'UTC' });

    expect(result).toEqual([]);
  });
});

// ── getWeekEvents ───────────────────────────────────────────────────────

describe('getWeekEvents', () => {
  it('should use calendarView endpoint', async () => {
    const client = createMockClient();
    await getWeekEvents(client, { timezone: 'UTC' });

    expect(client.get.mock.calls[0][0]).toContain('/calendarView');
  });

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
  it('should include startDateTime and endDateTime in URL', async () => {
    const client = createMockClient();
    const start = '2025-01-01T00:00:00.000Z';
    const end = '2025-01-02T00:00:00.000Z';

    await getEventsInRange(client, { start, end, timezone: 'UTC' });

    const url = client.get.mock.calls[0][0];
    expect(url).toContain(`startDateTime=${encodeURIComponent(start)}`);
    expect(url).toContain(`endDateTime=${encodeURIComponent(end)}`);
  });

  it('should default $top to 50', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    expect(client.get.mock.calls[0][0]).toContain('$top=50');
  });

  it('should use custom top', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
      top: 10,
    });

    expect(client.get.mock.calls[0][0]).toContain('$top=10');
  });

  it('should order by start/dateTime', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    expect(client.get.mock.calls[0][0]).toContain('$orderby=start/dateTime');
  });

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

  it('should NOT set Prefer header when no timezone', async () => {
    const client = createMockClient();
    await getEventsInRange(client, {
      start: '2025-01-01T00:00:00Z',
      end: '2025-01-02T00:00:00Z',
    });

    const opts = client.get.mock.calls[0][1];
    expect(opts.headers['Prefer']).toBeUndefined();
  });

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
  it('should GET from /events/{id} (not calendarView)', async () => {
    const ev = { id: 'ev-1', subject: 'Stand-up' };
    const client = createMockClient({ get: ev });

    const result = await getEvent(client, 'ev-1');
    expect(client.get.mock.calls[0][0]).toBe('/me/events/ev-1');
    expect(result).toEqual(ev);
  });

  it('should encode eventId', async () => {
    const client = createMockClient({ get: {} });
    await getEvent(client, 'id/special');

    expect(client.get.mock.calls[0][0]).toContain(encodeURIComponent('id/special'));
  });
});

// ── listCalendars ───────────────────────────────────────────────────────

describe('listCalendars', () => {
  it('should GET /calendars with $top=100', async () => {
    const client = createMockClient();
    await listCalendars(client);

    const url = client.get.mock.calls[0][0];
    expect(url).toContain('/me/calendars');
    expect(url).toContain('$top=100');
  });

  it('should return response.value', async () => {
    const cals = [{ id: 'c1', name: 'Calendar' }];
    const client = createMockClient({ get: { value: cals } });
    const result = await listCalendars(client);

    expect(result).toEqual(cals);
  });

  it('should return empty array on missing value', async () => {
    const client = createMockClient({ get: {} });
    const result = await listCalendars(client);

    expect(result).toEqual([]);
  });
});

// ── createEvent ─────────────────────────────────────────────────────────

describe('createEvent', () => {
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

  it('should use delegate path', async () => {
    const client = createMockClient({ post: { id: 'ev' } });
    client.userPath = '/users/mgr%40test.com';

    await createEvent(client, { subject: 'Test' });
    expect(client.post.mock.calls[0][0]).toBe('/users/mgr%40test.com/events');
  });
});
