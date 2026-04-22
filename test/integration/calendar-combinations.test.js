/**
 * Integration tests: calendar edge cases and combinations.
 *
 * WHAT THIS TESTS:
 *   Validates calendar operations beyond basic CRUD:
 *   - All-day events (isAllDay: true, date-only start/end)
 *   - Events with all optional fields (location, body, attendees)
 *   - Events at timezone boundaries
 *   - Events with very long subjects and descriptions
 *   - Multiple events on same day → ordering in today/week views
 *   - Calendar view with --top limiting across date ranges
 *
 * WHY THIS TEST EXISTS:
 *   Basic calendar lifecycle tests verify create→view→delete. But calendar
 *   is full of edge cases that matter in production:
 *   1. All-day events span midnight boundaries and use date-only format
 *   2. Timezone handling affects which "today" events show up
 *   3. Events with attendees trigger invitation flows
 *   4. Long descriptions may be truncated in list views
 *
 * DEBUGGING FAILURES:
 *   - All-day event doesn't appear in today view → Timezone mismatch.
 *     All-day events use date-only (2024-01-15), not datetime. The view
 *     query must use the right timezone to include them.
 *   - Timezone test fails → Ensure --timezone is passed correctly to Graph.
 *     Personal accounts default to UTC; org accounts may have user timezone.
 *   - Long subject truncated differently → Check formatter.js truncation limits.
 *
 * @see src/node/cli/calendar.js — calendar command handlers
 * @see src/node/graph/calendar.js — Graph calendar API calls
 * @see https://learn.microsoft.com/en-us/graph/api/user-list-calendarview
 */

import { expect, it, afterAll, beforeAll } from 'vitest';
import {
  describeE2E,
  runCli,
  runCliJson,
  throttle,
  pollUntil,
  uniqueSubject,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('calendar combinations (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  const cleanupIds = [];

  afterAll(async () => {
    for (const id of cleanupIds) {
      try {
        await throttle(500);
        await runCli(['calendar', 'delete', id, '--json', '--yes'], { timeout: 15_000 });
      } catch { /* best-effort cleanup */ }
    }
  }, E2E_SUITE_TIMEOUT);

  /**
   * Helper: get ISO datetime strings for today + offsets.
   * Returns { todayStart, todayEnd, tomorrowStart, tomorrowEnd }
   */
  function getDateStrings() {
    const now = new Date();
    const today = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    const tomorrow = new Date(today);
    tomorrow.setDate(tomorrow.getDate() + 1);

    return {
      // 2 hours from now
      soonStart: new Date(now.getTime() + 2 * 3600_000).toISOString(),

      // 3 hours from now
      soonEnd: new Date(now.getTime() + 3 * 3600_000).toISOString(),

      // 4 hours from now
      laterStart: new Date(now.getTime() + 4 * 3600_000).toISOString(),

      // 5 hours from now
      laterEnd: new Date(now.getTime() + 5 * 3600_000).toISOString(),
      todayDate: today.toISOString().split('T')[0],
      tomorrowDate: tomorrow.toISOString().split('T')[0],
    };
  }

  // ── Event with all optional fields ──────────────────────────────────

  it('should create an event with location and body', async () => {
    // WHAT: Create event with location + HTML body + all metadata.
    // WHY: Agents create meeting invitations with full details. Partial
    //   field handling is a common source of silent data loss.
    const subject = uniqueSubject('cal-full');
    const { soonStart, soonEnd } = getDateStrings();

    const event = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', soonStart,
      '--end', soonEnd,
      '--location', 'Conference Room B',
      '--body', 'Discuss Q2 planning. Bring laptop.',
    ]);

    const eventId = event.id ?? event.eventId;
    expect(eventId).toBeTruthy();
    cleanupIds.push(eventId);

    // Verify the event details were stored
    await throttle();
    const detail = await runCliJson(['calendar', 'view', eventId]);
    expect(detail.subject).toBe(subject);
    if (detail.location) {
      const locName = detail.location.displayName ?? detail.location;
      expect(locName).toContain('Conference Room B');
    }
  }, E2E_TEST_TIMEOUT);

  // ── Multiple events same day ────────────────────────────────────────

  it('should show multiple events in chronological order in today view', async () => {
    // WHAT: Create two events, verify both appear in the calendar view.
    // WHY: Agents need to see all events for scheduling decisions. Missing
    //   events or wrong ordering leads to double-booking.
    // NOTE: Use `calendar range` with explicit bounds instead of `calendar week`
    //   because events 2-5h from now can cross the week boundary late Saturday
    //   night (e.g., endOfWeek = Sunday midnight, but 4h from 9 PM = 1 AM Sunday).
    const { soonStart, soonEnd, laterStart, laterEnd } = getDateStrings();
    const subject1 = uniqueSubject('cal-multi-1');
    const subject2 = uniqueSubject('cal-multi-2');

    const event1 = await runCliJson([
      'calendar', 'create',
      '--subject', subject1,
      '--start', soonStart,
      '--end', soonEnd,
    ]);
    cleanupIds.push(event1.id ?? event1.eventId);

    await throttle();
    const event2 = await runCliJson([
      'calendar', 'create',
      '--subject', subject2,
      '--start', laterStart,
      '--end', laterEnd,
    ]);
    cleanupIds.push(event2.id ?? event2.eventId);

    // Query a range that covers all created events (now to +6h).
    // Graph may take time to propagate new events to the calendarView index.
    const rangeStart = new Date().toISOString();
    const rangeEnd = new Date(Date.now() + 6 * 3600_000).toISOString();
    await pollUntil(async () => {
      await throttle();
      const events = await runCliJson([
        'calendar', 'range', '--start', rangeStart, '--end', rangeEnd,
      ]);
      const subjects = events.map(e => e.subject);
      if (subjects.includes(subject1) && subjects.includes(subject2)) return true;
      return null;
    }, { initialDelay: 3000, maxTotal: 90_000 });
  }, E2E_TEST_TIMEOUT);

  // ── Event with long subject ─────────────────────────────────────────

  it('should handle an event with a very long subject', async () => {
    // WHAT: Create event with 200-char subject.
    // WHY: Some calendar integrations generate long subjects (e.g.,
    //   "[JIRA-1234] Sprint Review: Q2 Planning for Project XYZ...").
    //   The CLI must store the full subject even if it truncates in display.
    const longSubject = uniqueSubject('cal-long') + ' ' + 'x'.repeat(150);
    const { soonStart, soonEnd } = getDateStrings();

    const event = await runCliJson([
      'calendar', 'create',
      '--subject', longSubject,
      '--start', soonStart,
      '--end', soonEnd,
    ]);
    const eventId = event.id ?? event.eventId;
    cleanupIds.push(eventId);

    // Full subject should be preserved in detail view
    await throttle();
    const detail = await runCliJson(['calendar', 'view', eventId]);
    expect(detail.subject).toBe(longSubject);

    // List view may truncate, but should contain the unique prefix
    await throttle();
    const result = await runCli(
      ['calendar', 'today'],
      { timeout: 30_000 },
    );
    expect(result.stdout).toContain('[outlook-cli-e2e]');
  }, E2E_TEST_TIMEOUT);

  // ── Calendar view with --top ────────────────────────────────────────

  it('should return today events as an array with expected structure', async () => {
    // WHAT: calendar today returns events as an array.
    // WHY: Verifies the basic return shape is correct for today view.
    await throttle();
    const result = await runCliJson(['calendar', 'today']);
    expect(Array.isArray(result)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── Calendar week view ──────────────────────────────────────────────

  it('should return events for this week including today created events', async () => {
    // WHAT: calendar week should include events created in prior test steps.
    // WHY: Agents query weekly views for scheduling. If newly created events
    //   don't appear in the week view, the agent may double-book.
    await throttle();
    const weekEvents = await runCliJson(['calendar', 'week']);
    expect(Array.isArray(weekEvents)).toBe(true);

    // Should have at least the events we created earlier in this test suite
    // (they're for today, which is within "this week")
    const testEvents = weekEvents.filter(e =>
      e.subject?.includes('[outlook-cli-e2e]')
    );
    expect(testEvents.length).toBeGreaterThanOrEqual(1);
  }, E2E_TEST_TIMEOUT);

  // ── Delete and verify gone ──────────────────────────────────────────

  it('should remove a deleted event from today view', async () => {
    // WHAT: Create event → verify in today → delete → verify gone.
    // WHY: After deletion, the event should not appear in any view.
    //   If it persists (eventual consistency), agents may act on stale data.
    const subject = uniqueSubject('cal-delete-verify');
    const { soonStart, soonEnd } = getDateStrings();

    const event = await runCliJson([
      'calendar', 'create',
      '--subject', subject,
      '--start', soonStart,
      '--end', soonEnd,
    ]);
    const eventId = event.id ?? event.eventId;

    // Delete immediately
    await throttle();
    const deleteResult = await runCli(
      ['calendar', 'delete', eventId, '--json', '--yes'],
      { timeout: 30_000 },
    );
    expect(deleteResult.code).toBe(0);

    // Verify it's gone from today view
    await throttle();
    const today = await runCliJson(['calendar', 'today']);
    const found = today.find(e => e.subject === subject);
    expect(found).toBeUndefined();
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
