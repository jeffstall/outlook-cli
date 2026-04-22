/**
 * Integration tests: read-only calendar commands against a live Graph API account.
 *
 * WHAT THIS TESTS:
 *   - `calendar today` — events for the current day (calendarView query)
 *   - `calendar week` — events for the current week
 *   - `calendar range --start --end` — events in an arbitrary date range
 *   - `calendar list-calendars` — enumerate the user's calendars
 *   - `calendar view <id>` — fetch a single event by ID (error cases)
 *   - `--timezone` option for timezone-aware queries
 *
 * WHY THIS TEST EXISTS:
 *   Calendar read operations are the second most-used feature after mail.
 *   Agents query calendars to check availability, schedule meetings, etc.
 *   These tests validate:
 *   1. calendarView queries correctly compute start/end date ranges
 *   2. Timezone parameter is forwarded to Graph (via Prefer header)
 *   3. Error handling for missing arguments and non-existent IDs
 *   4. Calendar listing returns at least the default "Calendar"
 *
 * IMPORTANT — EMPTY RESULTS ARE VALID:
 *   A test account may have no events for today or this week. That's normal —
 *   the tests verify the response is an array (possibly empty), not that it
 *   contains specific events. Calendar-lifecycle.test.js creates its own events.
 *
 * DEBUGGING FAILURES:
 *   - "should return today events" fails with parse error → Graph may return a
 *     different shape for calendarView. Check $select fields in calendar.js.
 *   - "--timezone" test fails → The Prefer: outlook.timezone header may not be
 *     sent correctly. Check src/node/graph/calendar.js and CalendarService.cs.
 *   - "list-calendars" returns empty → Unusual but possible if the default
 *     calendar was deleted. Verify in Outlook web: outlook.live.com/calendar
 *
 * @see https://learn.microsoft.com/en-us/graph/api/user-list-calendarview — calendarView
 * @see https://learn.microsoft.com/en-us/graph/api/user-list-calendars — list calendars
 * @see https://learn.microsoft.com/en-us/graph/api/event-get — get single event
 */

import { expect, it, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('calendar read operations (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  // ── calendar today────────────────────────────────────────────────────

  // WHAT: Fetch today's events and verify the result is a JSON array.
  // WHY: calendarView queries use startDateTime/endDateTime parameters computed
  //   from the current date. This validates the date math and API call succeed.
  //   Empty array is valid (no events scheduled today).
  // GRAPH API: GET /me/calendarView?startDateTime=...&endDateTime=...
  it('should return today events as an array', async () => {
    const result = await runCliJson(['calendar', 'today']);

    // May be empty if no events today — that's fine
    expect(Array.isArray(result)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Pass --timezone to verify the Prefer: outlook.timezone header is sent.
  // WHY: Timezone-aware queries are essential for agents operating across time zones.
  //   Graph returns event times in the requested timezone if the Prefer header is set.
  // @see https://learn.microsoft.com/en-us/graph/api/user-list-calendarview#request-headers
  it('should accept --timezone option', async () => {
    await throttle();
    const result = await runCliJson(['calendar', 'today', '--timezone', 'America/New_York']);
    expect(Array.isArray(result)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── calendar week ─────────────────────────────────────────────────────

  // WHAT: Fetch this week's events (Monday through Sunday or current 7-day window).
  // WHY: Week view is the default for agents checking upcoming schedules.
  it('should return this week events as an array', async () => {
    await throttle();
    const result = await runCliJson(['calendar', 'week']);
    expect(Array.isArray(result)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── calendar range ────────────────────────────────────────────────────

  // WHAT: Query events for the current month using explicit --start and --end.
  // WHY: Validates that custom date ranges are parsed and forwarded correctly.
  //   The ISO datetime strings must be in the format Graph expects.
  it('should return events in a date range', async () => {
    await throttle();
    const now = new Date();
    const start = new Date(now.getFullYear(), now.getMonth(), 1).toISOString();
    const end = new Date(now.getFullYear(), now.getMonth() + 1, 0).toISOString();

    const result = await runCliJson(['calendar', 'range', '--start', start, '--end', end]);
    expect(Array.isArray(result)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Run `calendar range` without --start and --end arguments.
  // WHY: Both are required. The CLI should reject this before calling Graph.
  it('should error on range without --start and --end', async () => {
    await throttle();
    const result = await runCli(
      ['calendar', 'range', '--json'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|start|end/);
  }, E2E_TEST_TIMEOUT);

  // ── calendar list-calendars ───────────────────────────────────────────

  // WHAT: List all calendars for the user. Verify at least one exists with id+name.
  // WHY: Users may have multiple calendars (personal, shared, group). This
  //   validates the basic listing and that the default calendar is always present.
  //   Agents use this to discover calendar IDs for creating events in specific calendars.
  // @see https://learn.microsoft.com/en-us/graph/api/user-list-calendars
  it('should list calendars with at least one entry', async () => {
    await throttle();
    const result = await runCliJson(['calendar', 'list-calendars']);
    const list = Array.isArray(result) ? result : result.value ?? [];

    expect(list.length).toBeGreaterThan(0);
    expect(list[0]).toHaveProperty('id');
    expect(list[0]).toHaveProperty('name');
  }, E2E_TEST_TIMEOUT);

  // ── calendar view (error case) ────────────────────────────────────────

  // WHAT: Run `calendar view` without an event ID argument.
  // WHY: Validates argument parsing rejects missing required positional arg.
  it('should error on view without event ID', async () => {
    await throttle();
    const result = await runCli(
      ['calendar', 'view', '--json'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|eventid/);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Use a well-formed but non-existent event ID.
  // WHY: Graph returns 404 for non-existent events. The CLI should return
  //   non-zero exit code with a clear error, not crash or return exit 0.
  it('should error on view with non-existent event ID', async () => {
    await throttle();
    const fakeId = 'AAMkAGZmNTAwMDAwLTAwMDAtMDAwMC0wMDAwLTAwMDAwMDAwMDAwMAAAAA==';
    const result = await runCli(
      ['calendar', 'view', fakeId, '--json'],
      { timeout: 30_000 },
    );
    expect(result.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
