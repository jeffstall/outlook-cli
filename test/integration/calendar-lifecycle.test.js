/**
 * Integration tests: calendar event lifecycle (CRUD) against a live Graph API.
 *
 * WHAT THIS TESTS:
 *   Full lifecycle: create → verify (view by ID) → appear in views (today/week) →
 *   delete → verify deletion. Covers:
 *   - Creating events with subject, start, end, location, and body
 *   - Viewing events by ID with full detail
 *   - Eventual consistency for newly created events in calendarView
 *   - Deleting events by ID
 *   - Error handling for missing required arguments (--subject, --start/--end)
 *
 * WHY THIS TEST EXISTS:
 *   Calendar operations are write-heavy and have unique consistency challenges:
 *   1. Created events may take 5–10 seconds to appear in calendarView queries
 *   2. The `calendar delete` command must exist and work for test cleanup
 *   3. Location and body fields must survive the create→view round-trip
 *   4. Agents that schedule meetings need these operations to be reliable
 *
 * EVENTUAL CONSISTENCY:
 *   Graph's calendarView endpoint uses a different index than the direct event
 *   GET endpoint. A newly created event is immediately accessible via its ID
 *   (GET /me/events/{id}), but may take several seconds to appear in
 *   calendarView queries (/me/calendarView?startDateTime=...&endDateTime=...).
 *   The "today view" test uses pollUntil with the broader "week" view to avoid
 *   timezone edge-cases near midnight, with a 60-second timeout.
 *
 * CLEANUP:
 *   All created events are tracked in cleanupEventIds and deleted in afterAll.
 *   If cleanup fails (e.g., test timeout), stale events remain in the calendar
 *   with subjects prefixed "[E2E]" — these can be found and deleted manually.
 *
 * DEBUGGING FAILURES:
 *   - "create an event" fails → Check auth/permissions. Calendar.ReadWrite scope required.
 *   - "today view" times out → Eventual consistency. Try increasing pollUntil timeout.
 *     Also check if the event start time is in the current day (timezone issues at midnight).
 *   - "delete" fails → Event may already be deleted, or the delete command has a bug.
 *   - Location/body not round-tripping → Graph may normalize or HTML-wrap the content.
 *
 * @see https://learn.microsoft.com/en-us/graph/api/user-post-events — create event
 * @see https://learn.microsoft.com/en-us/graph/api/event-get — get event
 * @see https://learn.microsoft.com/en-us/graph/api/event-delete — delete event
 * @see https://learn.microsoft.com/en-us/graph/api/user-list-calendarview — calendarView
 */

import { expect, it, afterAll, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  pollUntil,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('calendar lifecycle (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  const cleanupEventIds = [];

  afterAll(async () => {
    for (const id of cleanupEventIds) {
      try {
        await throttle(500);
        await runCli(['calendar', 'delete', id, '--json', '--yes'], { timeout: 15_000 });
      } catch { /* best-effort */ }
    }
  }, E2E_SUITE_TIMEOUT);

  /**
   * Helper: compute ISO datetime strings for an event starting "minutes" from now.
   */
  function futureEvent(minutesFromNow = 30, durationMinutes = 30) {
    const start = new Date(Date.now() + minutesFromNow * 60_000);
    const end = new Date(start.getTime() + durationMinutes * 60_000);
    return {
      start: start.toISOString().replace(/\.\d{3}Z$/, ''),
      end: end.toISOString().replace(/\.\d{3}Z$/, ''),
    };
  }

  // ── calendar create ───────────────────────────────────────────────────

  it('should create an event with subject, start, and end', async () => {
    const times = futureEvent();
    const subject = `[E2E] create-basic ${Date.now()}`;

    const result = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', times.start,
      '--end', times.end,
      '--yes',
    ]);

    const eventId = result.id;
    expect(eventId).toBeTruthy();
    cleanupEventIds.push(eventId);
  }, E2E_TEST_TIMEOUT);

  it('should create an event with a location', async () => {
    await throttle();
    const times = futureEvent(60);
    const subject = `[E2E] create-location ${Date.now()}`;

    const result = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', times.start,
      '--end', times.end,
      '--location', 'Conference Room A',
      '--yes',
    ]);

    const eventId = result.id;
    expect(eventId).toBeTruthy();
    cleanupEventIds.push(eventId);

    // Verify location was set
    await throttle();
    const detail = await runCliJson(['calendar', 'view', eventId]);
    expect(detail.location?.displayName ?? '').toContain('Conference Room A');
  }, E2E_TEST_TIMEOUT);

  it('should create an event with a body', async () => {
    await throttle();
    const times = futureEvent(90);
    const subject = `[E2E] create-body ${Date.now()}`;

    const result = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', times.start,
      '--end', times.end,
      '--body', 'Meeting agenda: discuss E2E test coverage',
      '--yes',
    ]);

    const eventId = result.id;
    expect(eventId).toBeTruthy();
    cleanupEventIds.push(eventId);

    await throttle();
    const detail = await runCliJson(['calendar', 'view', eventId]);
    const bodyContent = detail.body?.content ?? '';
    expect(bodyContent).toContain('E2E test coverage');
  }, E2E_TEST_TIMEOUT);

  // ── calendar view ─────────────────────────────────────────────────────

  it('should view an event by ID with full detail', async () => {
    await throttle();
    const times = futureEvent(120);
    const subject = `[E2E] view-detail ${Date.now()}`;

    const created = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', times.start,
      '--end', times.end,
      '--yes',
    ]);
    const eventId = created.id;
    cleanupEventIds.push(eventId);

    await throttle();
    const detail = await runCliJson(['calendar', 'view', eventId]);
    expect(detail.subject).toBe(subject);
    expect(detail).toHaveProperty('start');
    expect(detail).toHaveProperty('end');
    expect(detail).toHaveProperty('organizer');
  }, E2E_TEST_TIMEOUT);

  // ── calendar today (with seeded event) ────────────────────────────────

  it('should show a newly created event in today view', async () => {
    await throttle();

    // Create event 5 minutes from now (within today)
    const times = futureEvent(5);
    const subject = `[E2E] today-check ${Date.now()}`;

    const created = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', times.start,
      '--end', times.end,
      '--yes',
    ]);
    cleanupEventIds.push(created.id);

    // WHY: Verify the event exists via direct GET before polling calendarView.
    // The direct GET endpoint (/me/events/{id}) is immediately consistent,
    // while calendarView uses a separate index that has eventual consistency.
    // This separates "event creation succeeded" from "event is indexed".
    await throttle();
    const directCheck = await runCliJson(['calendar', 'view', created.id]);
    expect(directCheck.subject).toBe(subject);

    // WHY: calendarView indexing can take 30s–5min depending on the tenant.
    // We use 300s (5 min) timeout because some Exchange tenants are very slow
    // to propagate newly created events to the calendarView index. 180s was
    // insufficient in CI and caused false failures. Using `calendar today`
    // instead of `calendar range` with computed bounds avoids timezone edge
    // cases from ISO string computation near midnight.
    await pollUntil(async () => {
      await throttle();
      const events = await runCliJson(['calendar', 'today']);

      // Return the matching event if found, or null to keep polling. The Array.isArray guard
      // prevents a crash on .find() if the CLI returns something unexpected.
      return Array.isArray(events)
        ? events.find((e) => e.subject === subject)
        : null;
    }, {
      initialDelay: 5000,
      maxTotal: 300_000,                               // 5 minutes — some tenants need 2+ minutes
      factor: 1.5,
      label: `calendar today for "${subject}"`,
    });
  }, E2E_TEST_TIMEOUT);

  // ── calendar delete ───────────────────────────────────────────────────

  it('should delete an event and return success', async () => {
    await throttle();
    const times = futureEvent(150);
    const subject = `[E2E] delete-test ${Date.now()}`;

    const created = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', times.start,
      '--end', times.end,
      '--yes',
    ]);
    const eventId = created.id;

    await throttle();
    const result = await runCliJson(['calendar', 'delete', eventId]);
    expect(result.success).toBe(true);
    expect(result.deleted).toBe(true);

    // Don't add to cleanupEventIds — already deleted
  }, E2E_TEST_TIMEOUT);

  it('should fail with clear error when creating without --subject', async () => {
    await throttle();
    const times = futureEvent();
    const result = await runCli(
      ['calendar', 'create', '--start', times.start, '--end', times.end, '--json', '--yes'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|subject/);
  }, E2E_TEST_TIMEOUT);

  it('should fail with clear error when creating without --start/--end', async () => {
    await throttle();
    const result = await runCli(
      ['calendar', 'create', '--subject', 'no-dates', '--json', '--yes'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|start|end/);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
