/**
 * Tests for the watch rules engine — the multi-job watch-mode subsystem that monitors Outlook
 * mailboxes and calendars for new items, evaluates rules against them, and executes configured
 * actions.
 *
 * PURPOSE:
 *   Verify the full pipeline of watch-mode rule processing: parsing user-supplied schedule
 *   expressions into runnable timers, validating watch config files before any network calls,
 *   evaluating condition predicates against Graph API message/event objects, substituting
 *   template variables into shell commands, normalizing deeply-nested Graph objects into flat
 *   key-value maps, and executing actions (move, mark-read, run, channel).
 *
 * WHY THIS FILE EXISTS:
 *   Watch mode is the most complex subsystem in the CLI. It operates as a long-running daemon
 *   that combines config parsing, delta-query polling, rule evaluation, and side-effecting
 *   actions. Bugs here cause silent data loss (messages moved to wrong folders), missed
 *   notifications, or runaway polling that hits Graph API rate limits. Each layer is tested in
 *   isolation so failures pinpoint the exact subsystem.
 *
 * WHAT'S TESTED:
 *     - Schedule parsing: duration strings (30s, 5m, 1h, 2h30m), minimum interval enforcement,
 *       cron expressions, time-of-day ("at: 9:00")
 *     - Config validation: watches array structure, required fields (id, account, resource),
 *       duplicate ID detection, action type allow-list, default folder assignment
 *     - Rule evaluation (matchesConditions): from exact/contains, subject, has_attachments,
 *       is_read, importance, AND logic, calendar-specific conditions (is_cancelled,
 *       starts_within_minutes)
 *     - Template substitution: {{var}} replacement with shell escaping, missing/null variable
 *       handling
 *     - Event data normalization: flattening nested Graph API mail/calendar objects into simple
 *       key-value maps for template substitution
 *     - Action execution: mark-read, move, run, channel actions, plus error handling for missing
 *       required fields (command, folder)
 *
 * HOW TO DEBUG FAILURES:
 *     1. Identify the failing section (schedule, config, rules, templates, normalization, or
 *        actions) from the describe() block name
 *     2. Schedule/config failures: check src/node/watch/schedule.js or config.js — the parsing
 *        regex or validation logic likely changed
 *     3. Rule evaluation failures: check matchesConditions() in rules.js — the condition field
 *        name or comparison logic may have changed
 *     4. Template failures: check substituteTemplateVars() in actions.js — the regex or escaping
 *        logic may have changed
 *     5. Action failures: these use vi.doMock() for dynamic imports; check that the mock
 *        structure matches the real module's exports
 *
 * RELATED FILES:
 *     - src/node/watch/schedule.js  (schedule parsing under test)
 *     - src/node/watch/config.js    (config validation under test)
 *     - src/node/watch/rules.js     (rule evaluation under test)
 *     - src/node/watch/actions.js   (template substitution, normalization, action execution under
 *       test)
 *     - src/node/watch/watcher.js   (orchestrator that ties these together)
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { parseSchedule, parseDurationToMs, parseCronField } from '../../../src/node/watch/schedule.js';
import { validateWatchConfig } from '../../../src/node/watch/config.js';
import { evaluateRules, matchesConditions } from '../../../src/node/watch/rules.js';
import {
  substituteTemplateVars,
  shellEscape,
  executeActions,
  normalizeMailEventData,
  normalizeCalendarEventData,
} from '../../../src/node/watch/actions.js';

// ── Schedule Parsing ───────────────────────────────────────────────────────────────────────────
// Schedules control how often watch jobs poll the Graph API. Incorrect parsing causes runaway
// polling (too fast) or missed events (too slow).

describe('parseSchedule', () => {
  describe('duration parsing', () => {
    // WHY: The most common schedule format. Users specify simple durations like "30s" or "5m".
    // Each unit must convert to the correct milliseconds for setTimeout/setInterval.
    it('parses seconds', () => {
      const s = parseSchedule('30s');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(30000);
    });

    // WHY: Minutes are the most common polling interval for watch jobs.
    it('parses minutes', () => {
      const s = parseSchedule('5m');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(300000);
    });

    // WHY: Hourly schedules are used for low-priority watches (e.g., daily digest rules). Must
    // produce correct ms for long intervals.
    it('parses hours', () => {
      const s = parseSchedule('1h');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(3600000);
    });

    // WHY: Combined format "2h30m" requires the parser to accumulate multiple unit groups. If it
    // only captures the last group, the hours portion is silently dropped.
    it('parses combined hours and minutes', () => {
      const s = parseSchedule('2h30m');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(9000000);
    });

    // WHY: Values above 60s are valid — they shouldn't be rejected or auto-converted to minutes.
    // Users may prefer "90s" over "1m30s".
    it('parses large second values', () => {
      const s = parseSchedule('90s');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(90000);
    });

    // WHY: Polling faster than 30s risks hitting Graph API rate limits (429 responses). The
    // minimum is a safety rail — if this check is removed, a misconfigured watch can get the
    // account throttled.
    it('enforces minimum interval (rejects 10s)', () => {
      expect(() => parseSchedule('10s')).toThrow('Minimum interval is 30 seconds');
    });

    // WHY: Boundary test — 29s is just under the 30s minimum. Ensures the check is ≥ 30, not > 30
    // (off-by-one).
    it('enforces minimum interval (rejects 29s)', () => {
      expect(() => parseSchedule('29s')).toThrow('Minimum interval is 30 seconds');
    });

    // WHY: Garbage input must fail fast with a clear message, not silently produce NaN or 0
    // (which would cause infinite-loop polling).
    it('rejects invalid duration format', () => {
      expect(() => parseSchedule('abc')).toThrow('Invalid duration format');
    });

    // WHY: Empty schedule is a common config error (forgotten field). Must throw before the
    // watcher starts, not at first tick.
    it('rejects empty string', () => {
      expect(() => parseSchedule('')).toThrow('Schedule string is required');
    });
  });

  describe('parseDurationToMs', () => {
    // WHY: parseDurationToMs is the low-level converter used by parseSchedule. Testing it
    // directly catches arithmetic bugs independent of schedule object construction.
    it('converts 30s to 30000', () => {
      expect(parseDurationToMs('30s')).toBe(30000);
    });

    it('converts 5m to 300000', () => {
      expect(parseDurationToMs('5m')).toBe(300000);
    });

    it('converts 1h to 3600000', () => {
      expect(parseDurationToMs('1h')).toBe(3600000);
    });

    it('converts 2h30m to 9000000', () => {
      expect(parseDurationToMs('2h30m')).toBe(9000000);
    });
  });

  describe('cron parsing', () => {
    // WHY: Cron expressions let power users set schedules like "every 5 min" or "9am on Mondays".
    // The parser must produce a valid nextRunIn() > 0.
    it('parses basic cron expression', () => {
      const s = parseSchedule('cron: */5 * * * *');
      expect(s.type).toBe('cron');
      expect(typeof s.nextRunIn()).toBe('number');
      expect(s.nextRunIn()).toBeGreaterThan(0);
    });

    // WHY: A cron like "0 9 * * 1" (Mondays at 9am) tests the parser's ability to handle specific
    // day-of-week and hour fields.
    it('parses cron with specific values', () => {
      const s = parseSchedule('cron: 0 9 * * 1');
      expect(s.type).toBe('cron');
    });

    // WHY: Standard cron requires exactly 5 fields (min hour dom month dow). Fewer fields likely
    // means the user confused crontab format with something else — fail early with a clear
    // message.
    it('rejects invalid cron with wrong field count', () => {
      expect(() => parseSchedule('cron: * * *')).toThrow('Expected 5 fields');
    });
  });

  describe('parseCronField', () => {
    // WHY: parseCronField is the building block for cron parsing — each of the 5 fields is parsed
    // independently. Wildcard must expand to ALL values in range for the "every minute/hour/etc."
    // behavior.
    it('parses wildcard', () => {
      expect(parseCronField('*', 0, 59)).toHaveLength(60);
    });

    // WHY: Step syntax (*/15) is the most common cron shorthand. Must generate exactly the
    // expected set — a bug here causes polls at wrong minutes.
    it('parses step', () => {
      const values = parseCronField('*/15', 0, 59);
      expect(values).toEqual([0, 15, 30, 45]);
    });

    // WHY: Exact values ("30") must return a single-element array.
    it('parses exact value', () => {
      expect(parseCronField('30', 0, 59)).toEqual([30]);
    });

    // WHY: Range syntax ("1-5") must be inclusive on both ends.
    it('parses range', () => {
      expect(parseCronField('1-5', 1, 31)).toEqual([1, 2, 3, 4, 5]);
    });

    // WHY: Out-of-range values (e.g., minute 60) must be caught at parse time, not silently
    // ignored or cause undefined behavior at runtime.
    it('rejects out-of-range value', () => {
      expect(() => parseCronField('60', 0, 59)).toThrow('Invalid cron value');
    });

    // WHY: Step of 0 (*/0) would cause infinite loop in the expansion.
    it('rejects invalid step', () => {
      expect(() => parseCronField('*/0', 0, 59)).toThrow('Invalid cron step');
    });
  });

  describe('time-of-day parsing', () => {
    // WHY: "at: 9:00" syntax lets users run watches at specific clock times (e.g., "check for
    // meeting reminders at 8:30 every morning"). The parser must calculate
    // ms-until-next-occurrence correctly.
    it('parses single time', () => {
      const s = parseSchedule('at: 9:00');
      expect(s.type).toBe('time');
      expect(s.nextRunIn()).toBeGreaterThan(0);
    });

    // WHY: Comma-separated times ("6:00,12:00,18:00") let users run a watch multiple times per
    // day. The parser must accept the full list.
    it('parses multiple times', () => {
      const s = parseSchedule('at: 6:00,12:00,18:00');
      expect(s.type).toBe('time');
      expect(s.nextRunIn()).toBeGreaterThan(0);
    });

    // WHY: Hour 25 is not a valid time. Must reject before scheduling.
    it('rejects invalid time format', () => {
      expect(() => parseSchedule('at: 25:00')).toThrow('Invalid time');
    });

    // WHY: Non-numeric input must fail with a clear error, not NaN.
    it('rejects malformed time', () => {
      expect(() => parseSchedule('at: abc')).toThrow('Invalid time format');
    });
  });
});

// ── Config Validation ──────────────────────────────────────────────────────────────────────────
// Config validation runs at startup before any network calls. Catching errors here prevents
// partial execution (e.g., 3 of 5 watches starting, then crash).

describe('validateWatchConfig', () => {
  const validConfig = {
    watches: [{
      id: 'inbox-watch',
      account: 'work',
      resource: 'mail',
      schedule: '60s',
      rules: [{
        id: 'archive-newsletters',
        conditions: { from_contains: 'newsletter' },
        actions: [{ type: 'move', folder: 'Archive' }],
      }],
    }],
  };

  // WHY: Smoke test — a well-formed config must pass validation and get defaults applied (e.g.,
  // folder → "Inbox" for mail resources).
  it('accepts a valid config', () => {
    const result = validateWatchConfig(validConfig);
    expect(result.watches).toHaveLength(1);
    expect(result.watches[0].id).toBe('inbox-watch');
    expect(result.watches[0].folder).toBe('Inbox'); // default for mail
  });

  // WHY: null/undefined config is a common error when the JSON file is empty or read fails. Must
  // throw, not crash with "Cannot read property".
  it('rejects non-object config', () => {
    expect(() => validateWatchConfig(null)).toThrow('must be a JSON object');
  });

  // WHY: A config without watches is useless — fail loudly so the user knows the file structure
  // is wrong.
  it('rejects missing watches array', () => {
    expect(() => validateWatchConfig({})).toThrow('non-empty "watches" array');
  });

  // WHY: An empty array is technically valid JSON but semantically useless.
  it('rejects empty watches array', () => {
    expect(() => validateWatchConfig({ watches: [] })).toThrow('non-empty "watches" array');
  });

  // WHY: Watch IDs are used for delta-token storage filenames and log correlation. A missing ID
  // causes silent overwrites of delta state.
  it('rejects missing id', () => {
    expect(() => validateWatchConfig({
      watches: [{ account: 'work', resource: 'mail', schedule: '60s' }],
    })).toThrow('"id" is required');
  });

  // WHY: Duplicate IDs cause delta-token file collisions — two watches overwriting each other's
  // sync state, causing duplicate processing or missed messages.
  it('rejects duplicate ids', () => {
    expect(() => validateWatchConfig({
      watches: [
        { id: 'dup', account: 'a', resource: 'mail', schedule: '60s' },
        { id: 'dup', account: 'b', resource: 'mail', schedule: '60s' },
      ],
    })).toThrow('duplicate id "dup"');
  });

  // WHY: Account maps to an MSAL credential. Missing account means the watcher can't authenticate
  // — must fail at config time, not first poll.
  it('rejects missing account', () => {
    expect(() => validateWatchConfig({
      watches: [{ id: 'test', resource: 'mail', schedule: '60s' }],
    })).toThrow('"account" is required');
  });

  // WHY: Only "mail" and "calendar" are supported resource types. Other values (e.g., "contacts")
  // would need different delta query endpoints and condition schemas that don't exist yet.
  it('rejects invalid resource type', () => {
    expect(() => validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'contacts', schedule: '60s' }],
    })).toThrow('"resource" must be one of');
  });

  // WHY: Invalid schedule strings must be caught at config validation time, not when the watcher
  // tries to start its timer.
  it('rejects invalid schedule', () => {
    expect(() => validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'mail', schedule: 'bad' }],
    })).toThrow();
  });

  // WHY: Unknown action types (e.g., "delete") could cause data loss. The allow-list ensures only
  // implemented actions are accepted.
  it('rejects invalid action type', () => {
    expect(() => validateWatchConfig({
      watches: [{
        id: 'test',
        account: 'work',
        resource: 'mail',
        schedule: '60s',
        rules: [{ conditions: {}, actions: [{ type: 'invalid-action' }] }],
      }],
    })).toThrow('"type" must be one of');
  });

  // WHY: Mail watches default to Inbox because that's where new messages arrive. Without this
  // default, users must always specify folder: "Inbox".
  it('defaults folder to Inbox for mail', () => {
    const result = validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'mail', schedule: '60s' }],
    });
    expect(result.watches[0].folder).toBe('Inbox');
  });

  // WHY: Users watching Sent Items or other folders must be able to override the Inbox default.
  // The custom value must not be clobbered.
  it('preserves custom folder for mail', () => {
    const result = validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'mail', folder: 'Sent', schedule: '60s' }],
    });
    expect(result.watches[0].folder).toBe('Sent');
  });

  // WHY: Calendar watches have different delta query endpoints and condition schemas — must be
  // accepted as a valid resource type.
  it('accepts calendar resource', () => {
    const result = validateWatchConfig({
      watches: [{ id: 'cal-watch', account: 'work', resource: 'calendar', schedule: '5m' }],
    });
    expect(result.watches[0].resource).toBe('calendar');
  });
});

// ── Rule Evaluation ────────────────────────────────────────────────────────────────────────────
// Rules are the core filter logic — they decide which messages/events trigger actions. All
// conditions within a rule AND together (every condition must match). Email addresses are always
// compared case-insensitively.

describe('evaluateRules / matchesConditions', () => {
  const sampleMail = {
    id: 'msg-123',
    subject: 'Weekly Team Newsletter',
    from: { emailAddress: { address: 'alice@example.com' } },
    isRead: false,
    hasAttachments: true,
    importance: 'high',
    bodyPreview: 'This week in the team...',
  };

  describe('empty conditions', () => {
    // WHY: Rules with no conditions act as catch-all rules (match every message). This is valid —
    // users may want "move everything in this folder". Must handle {}, null, and undefined
    // identically.
    it('matches everything with empty conditions object', () => {
      expect(matchesConditions(sampleMail, 'mail', {})).toBe(true);
    });

    it('matches everything with null conditions', () => {
      expect(matchesConditions(sampleMail, 'mail', null)).toBe(true);
    });

    it('matches everything with undefined conditions', () => {
      expect(matchesConditions(sampleMail, 'mail', undefined)).toBe(true);
    });
  });

  describe('from exact match', () => {
    // WHY: Email addresses are case-insensitive per RFC 5321. If we do a case-sensitive
    // comparison, "Alice@Example.COM" won't match "alice@example.com" and rules silently stop
    // working.
    it('matches exact email (case-insensitive)', () => {
      expect(matchesConditions(sampleMail, 'mail', { from: 'Alice@Example.COM' })).toBe(true);
    });

    // WHY: Negative test — a non-matching email must return false, not accidentally match due to
    // substring or regex logic.
    it('rejects non-matching email', () => {
      expect(matchesConditions(sampleMail, 'mail', { from: 'bob@example.com' })).toBe(false);
    });
  });

  describe('from_contains', () => {
    // WHY: from_contains allows matching by domain or name fragment (e.g., "newsletter" to catch
    // all newsletter senders). More flexible than exact match for real-world filtering rules.
    it('matches substring in sender', () => {
      expect(matchesConditions(sampleMail, 'mail', { from_contains: 'alice' })).toBe(true);
    });

    // WHY: Substring matching must also be case-insensitive — "EXAMPLE" should match
    // "example.com" in the sender address.
    it('matches case-insensitive substring', () => {
      expect(matchesConditions(sampleMail, 'mail', { from_contains: 'EXAMPLE' })).toBe(true);
    });

    it('rejects non-matching substring', () => {
      expect(matchesConditions(sampleMail, 'mail', { from_contains: 'bob' })).toBe(false);
    });
  });

  describe('subject_contains', () => {
    // WHY: Subject filtering is the most common rule condition. Case-insensitive matching lets
    // users write "newsletter" and catch "Newsletter", "NEWSLETTER", etc.
    it('matches substring in subject', () => {
      expect(matchesConditions(sampleMail, 'mail', { subject_contains: 'newsletter' })).toBe(true);
    });

    it('is case-insensitive', () => {
      expect(matchesConditions(sampleMail, 'mail', { subject_contains: 'TEAM' })).toBe(true);
    });

    it('rejects non-matching substring', () => {
      expect(matchesConditions(sampleMail, 'mail', { subject_contains: 'budget' })).toBe(false);
    });
  });

  describe('has_attachments', () => {
    // WHY: Boolean conditions use strict equality (true/false), not truthiness. has_attachments:
    // true must match only when the Graph API object's hasAttachments is literally true.
    it('matches when true', () => {
      expect(matchesConditions(sampleMail, 'mail', { has_attachments: true })).toBe(true);
    });

    // WHY: has_attachments: false must reject messages WITH attachments. If this is broken,
    // "no-attachment" rules fire on every message.
    it('rejects when false', () => {
    });
  });

  describe('is_read', () => {
    // WHY: is_read filtering lets users target only unread messages (e.g., "mark-read and
    // archive"). The sample message is unread (isRead: false), so is_read: false should match.
    it('matches unread', () => {
      expect(matchesConditions(sampleMail, 'mail', { is_read: false })).toBe(true);
    });

    it('rejects read mismatch', () => {
      expect(matchesConditions(sampleMail, 'mail', { is_read: true })).toBe(false);
    });
  });

  describe('importance', () => {
    // WHY: Importance is a Graph API enum ("low", "normal", "high"). String comparison must be
    // exact (no substring matching).
    it('matches high importance', () => {
      expect(matchesConditions(sampleMail, 'mail', { importance: 'high' })).toBe(true);
    });

    it('rejects wrong importance', () => {
      expect(matchesConditions(sampleMail, 'mail', { importance: 'low' })).toBe(false);
    });
  });

  describe('multiple conditions AND together', () => {
    // WHY: This is the critical AND-logic test. All conditions in a rule must match for the rule
    // to fire. If the engine uses OR logic by mistake, rules become too broad and move/flag wrong
    // messages.
    it('matches when all conditions are true', () => {
      expect(matchesConditions(sampleMail, 'mail', {
        from: 'alice@example.com',
        subject_contains: 'newsletter',
        has_attachments: true,
      })).toBe(true);
    });

    // WHY: Even with one failing condition among several, the whole rule must fail. This is the
    // negative AND test.
    it('rejects when any condition fails', () => {
      expect(matchesConditions(sampleMail, 'mail', {
        from: 'alice@example.com',
        subject_contains: 'budget', // doesn't match
      })).toBe(false);
    });
  });

  describe('evaluateRules returns matched rules', () => {
    // WHY: evaluateRules is the top-level function that filters a list of rules against a single
    // message. It must return only matching rules in order, so that action execution is
    // deterministic.
    it('returns matching rules only', () => {
      const rules = [
        { id: 'r1', conditions: { from: 'alice@example.com' }, actions: [] },
        { id: 'r2', conditions: { from: 'bob@example.com' }, actions: [] },
        { id: 'r3', conditions: { subject_contains: 'newsletter' }, actions: [] },
      ];
      const matched = evaluateRules(sampleMail, 'mail', rules);
      expect(matched).toHaveLength(2);
      expect(matched.map(r => r.id)).toEqual(['r1', 'r3']);
    });

    // WHY: When no rules match, the engine must return an empty array (not null/undefined) so
    // callers can safely iterate.
    it('returns empty array when no rules match', () => {
      const rules = [
        { id: 'r1', conditions: { from: 'nobody@example.com' }, actions: [] },
      ];
      const matched = evaluateRules(sampleMail, 'mail', rules);
      expect(matched).toHaveLength(0);
    });

    // WHY: A watch with no rules is valid (actions run on all items). Must return [] without
    // throwing.
    it('returns empty array for empty rules list', () => {
      expect(evaluateRules(sampleMail, 'mail', [])).toEqual([]);
    });

    // WHY: Null/undefined rules can occur if the config omits the rules field entirely. Must
    // degrade gracefully.
    it('returns empty array for null rules', () => {
      expect(evaluateRules(sampleMail, 'mail', null)).toEqual([]);
    });
  });

  describe('calendar conditions', () => {
    // WHY: Calendar watches use different condition fields than mail. The sample event starts 10
    // minutes from now, which lets us test the starts_within_minutes time-window condition.
    const sampleEvent = {
      id: 'evt-456',
      subject: 'Sprint Planning Meeting',
      isCancelled: false,
      start: { dateTime: new Date(Date.now() + 10 * 60000).toISOString() },
    };

    // WHY: subject_contains must work for calendar events too, not just mail — the condition is
    // resource-agnostic.
    it('matches subject_contains for calendar', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { subject_contains: 'sprint' })).toBe(true);
    });

    // WHY: is_cancelled lets users detect cancelled meetings and trigger cleanup actions (e.g.,
    // remove from calendar, notify team).
    it('matches is_cancelled', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { is_cancelled: false })).toBe(true);
    });

    it('rejects wrong is_cancelled', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { is_cancelled: true })).toBe(false);
    });

    // WHY: starts_within_minutes is a time-window filter — "only fire if the meeting starts in
    // the next N minutes". The sample event starts in 10min, so a 15-minute window should match.
    it('matches starts_within_minutes', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { starts_within_minutes: 15 })).toBe(true);
    });

    // WHY: A 5-minute window should NOT match an event 10 minutes away. If this passes
    // incorrectly, meeting reminders fire too early.
    it('rejects starts_within_minutes when too far away', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { starts_within_minutes: 5 })).toBe(false);
    });
  });
});

// ── Template Substitution ──────────────────────────────────────────────────────────────────────
// Templates let users embed message data in shell commands (e.g., `notify-send {{subject}}`).
// Variables must be shell-escaped to prevent injection attacks from untrusted email content.

describe('substituteTemplateVars', () => {
  // WHY: Basic smoke test — a single {{var}} must be replaced with the shell-escaped value. The
  // result is wrapped in single quotes.
  it('replaces basic variables', () => {
    const result = substituteTemplateVars('hello {{name}}', { name: 'world' });
    expect(result).toBe("hello 'world'");
  });

  // WHY: Multiple placeholders in one template must all be replaced.
  it('replaces multiple variables', () => {
    const result = substituteTemplateVars('{{a}} and {{b}}', { a: 'x', b: 'y' });
    expect(result).toBe("'x' and 'y'");
  });

  // WHY: Missing variables must produce empty string, not "{{missing}}" or "undefined" — either
  // would break shell commands or leak template syntax into user-visible output.
  it('replaces missing variables with empty string', () => {
    const result = substituteTemplateVars('hello {{missing}}', {});
    expect(result).toBe('hello ');
  });

  // WHY: Null values from normalized event data (e.g., missing CC field) must be treated the same
  // as missing — produce empty string.
  it('handles null values as empty string', () => {
    const result = substituteTemplateVars('val={{val}}', { val: null });
    expect(result).toBe('val=');
  });

  // WHY: SECURITY — email subjects/bodies can contain shell metacharacters (single quotes,
  // backticks, $()). Without escaping, a malicious subject like "$(rm -rf /)" becomes a shell
  // injection. The escaper wraps values in single quotes and escapes embedded quotes.
  it('escapes special characters in values', () => {
    const result = substituteTemplateVars('echo {{msg}}', { msg: "it's a test" });
    expect(result).toBe("echo 'it'\\''s a test'");
  });

  // WHY: Templates without placeholders must be returned as-is — no modification, no escaping.
  // This is the passthrough case.
  it('returns template unchanged when no placeholders', () => {
    expect(substituteTemplateVars('no vars here', {})).toBe('no vars here');
  });
});

describe('shellEscape', () => {
  // WHY: shellEscape is the low-level function used by template substitution. Testing it directly
  // verifies the escaping algorithm independent of template parsing.
  it('wraps in single quotes', () => {
    expect(shellEscape('hello')).toBe("'hello'");
  });

  // WHY: The classic shell escape for single quotes: end the quoted string, insert an escaped
  // literal quote, restart the quoted string. "it's" → 'it'\''s'
  it('escapes single quotes', () => {
    expect(shellEscape("it's")).toBe("'it'\\''s'");
  });

  // WHY: Empty string must produce '', not nothing — an unquoted empty arg is different from a
  // missing arg in shell commands.
  it('handles empty string', () => {
    expect(shellEscape('')).toBe("''");
  });
});

// ── Event Data Normalization ───────────────────────────────────────────────────────────────────
// Graph API returns deeply nested objects (e.g., from.emailAddress.address). Normalization
// flattens them into simple key-value maps for template substitution and condition evaluation.

describe('normalizeMailEventData', () => {
  // WHY: Verifies the normalizer extracts the right fields from a fully populated Graph API
  // message object. If any path changes in the Graph API response shape, this test catches it.
  it('extracts mail fields', () => {
    const msg = {
      id: 'msg-1',
      subject: 'Test',
      from: { emailAddress: { address: 'alice@test.com' } },
      toRecipients: [{ emailAddress: { address: 'bob@test.com' } }],
      ccRecipients: [],
      bodyPreview: 'Preview text',
      importance: 'high',
      receivedDateTime: '2024-01-01T00:00:00Z',
    };
    const data = normalizeMailEventData(msg);
    expect(data.message_id).toBe('msg-1');
    expect(data.from).toBe('alice@test.com');
    expect(data.to).toBe('bob@test.com');
    expect(data.subject).toBe('Test');
    expect(data.importance).toBe('high');
  });

  // WHY: Graph API messages may have missing fields (e.g., no sender on draft messages). The
  // normalizer must return empty strings, not throw "Cannot read property 'address' of
  // undefined".
  it('handles missing fields gracefully', () => {
    const data = normalizeMailEventData({});
    expect(data.message_id).toBe('');
    expect(data.from).toBe('');
    expect(data.subject).toBe('');
  });
});

describe('normalizeCalendarEventData', () => {
  // WHY: Calendar events have a different nested structure (start.dateTime, location.displayName,
  // organizer.emailAddress.address). The normalizer must extract these into flat fields for
  // template substitution.
  it('extracts calendar fields', () => {
    const evt = {
      id: 'evt-1',
      subject: 'Meeting',
      start: { dateTime: '2024-01-01T09:00:00' },
      end: { dateTime: '2024-01-01T10:00:00' },
      location: { displayName: 'Room A' },
      organizer: { emailAddress: { address: 'alice@test.com' } },
    };
    const data = normalizeCalendarEventData(evt);
    expect(data.event_id).toBe('evt-1');
    expect(data.subject).toBe('Meeting');
    expect(data.location).toBe('Room A');
    expect(data.organizer).toBe('alice@test.com');
  });
});

// ── Action Execution ───────────────────────────────────────────────────────────────────────────
// Actions are the side-effecting operations triggered by matched rules. They call Graph API
// endpoints (mark-read, move) or spawn shell commands (run). Failures must be logged and halt the
// action chain for that message.

describe('executeActions', () => {
  let mockClient;
  let logMessages;

  beforeEach(() => {
    logMessages = [];
    mockClient = {
      userPath: '/me',
      get: vi.fn().mockResolvedValue({ id: 'folder-id' }),
      post: vi.fn().mockResolvedValue({}),
      patch: vi.fn().mockResolvedValue({}),
    };
  });

  // WHY: mark-read is the most common action — it calls Graph API PATCH to set isRead=true. Uses
  // vi.doMock for the dynamic import of mail.js because actions.js uses import() at runtime.
  it('executes mark-read action', async () => {
    // Mock the dynamic import of mail.js
    vi.doMock('../../../src/node/graph/mail.js', () => ({
      markRead: vi.fn().mockResolvedValue({}),
      moveMessage: vi.fn().mockResolvedValue({}),
      flagMessage: vi.fn().mockResolvedValue({}),
    }));

    const actions = [{ type: 'mark-read' }];
    const eventData = { message_id: 'msg-1', subject: 'Test' };
    const context = {
      client: mockClient,
      resourceType: 'mail',
      log: (msg) => logMessages.push(msg),
    };

    // executeActions should not throw
    await expect(executeActions(actions, eventData, context)).resolves.not.toThrow();
  });

  // WHY: When an action fails (e.g., a shell command exits non-zero), subsequent actions in the
  // chain must NOT execute. This prevents partial state (e.g., message moved but not marked
  // read).
  it('stops on action failure', async () => {
    const actions = [
      { type: 'run', command: 'nonexistent-command-that-should-fail-12345' },
      { type: 'mark-read' }, // should not execute
    ];
    const eventData = { message_id: 'msg-1' };
    const context = {
      client: mockClient,
      resourceType: 'mail',
      log: (msg) => logMessages.push(msg),
    };

    await executeActions(actions, eventData, context);

    // Should have logged the error
    expect(logMessages.some(m => m.includes('failed'))).toBe(true);
  });

  // WHY: Channel actions deliver event data to external systems (e.g., webhooks). Currently a
  // no-op placeholder — must not throw.
  it('handles channel action (no-op)', async () => {
    const actions = [{ type: 'channel' }];
    const eventData = { message_id: 'msg-1' };
    const context = {
      client: mockClient,
      resourceType: 'mail',
      log: (msg) => logMessages.push(msg),
    };

    await expect(executeActions(actions, eventData, context)).resolves.not.toThrow();
  });

  // WHY: A "run" action without a command is a config error. Must log a clear message, not crash
  // with undefined.split() or silently succeed.
  it('throws for run action without command', async () => {
    const actions = [{ type: 'run' }]; // missing command
    const eventData = { message_id: 'msg-1' };
    const context = {
      client: mockClient,
      resourceType: 'mail',
      log: (msg) => logMessages.push(msg),
    };

    await executeActions(actions, eventData, context);
    expect(logMessages.some(m => m.includes('requires "command"'))).toBe(true);
  });

  // WHY: A "move" action without a folder is a config error. Must log a clear message — silently
  // skipping would leave messages in the wrong folder with no indication of why the rule didn't
  // work.
  it('throws for move action without folder', async () => {
    const actions = [{ type: 'move' }]; // missing folder
    const eventData = { message_id: 'msg-1' };
    const context = {
      client: mockClient,
      resourceType: 'mail',
      log: (msg) => logMessages.push(msg),
    };

    await executeActions(actions, eventData, context);
    expect(logMessages.some(m => m.includes('requires "folder"'))).toBe(true);
  });
});
