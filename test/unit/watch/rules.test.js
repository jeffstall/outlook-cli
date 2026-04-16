/**
 * Tests for the watch rules engine: schedule parsing, config validation,
 * rule evaluation, template substitution, and action execution.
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

// ── Schedule Parsing ─────────────────────────────────────────────────────────

describe('parseSchedule', () => {
  describe('duration parsing', () => {
    it('parses seconds', () => {
      const s = parseSchedule('30s');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(30000);
    });

    it('parses minutes', () => {
      const s = parseSchedule('5m');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(300000);
    });

    it('parses hours', () => {
      const s = parseSchedule('1h');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(3600000);
    });

    it('parses combined hours and minutes', () => {
      const s = parseSchedule('2h30m');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(9000000);
    });

    it('parses large second values', () => {
      const s = parseSchedule('90s');
      expect(s.type).toBe('interval');
      expect(s.nextRunIn()).toBe(90000);
    });

    it('enforces minimum interval (rejects 10s)', () => {
      expect(() => parseSchedule('10s')).toThrow('Minimum interval is 30 seconds');
    });

    it('enforces minimum interval (rejects 29s)', () => {
      expect(() => parseSchedule('29s')).toThrow('Minimum interval is 30 seconds');
    });

    it('rejects invalid duration format', () => {
      expect(() => parseSchedule('abc')).toThrow('Invalid duration format');
    });

    it('rejects empty string', () => {
      expect(() => parseSchedule('')).toThrow('Schedule string is required');
    });
  });

  describe('parseDurationToMs', () => {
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
    it('parses basic cron expression', () => {
      const s = parseSchedule('cron: */5 * * * *');
      expect(s.type).toBe('cron');
      expect(typeof s.nextRunIn()).toBe('number');
      expect(s.nextRunIn()).toBeGreaterThan(0);
    });

    it('parses cron with specific values', () => {
      const s = parseSchedule('cron: 0 9 * * 1');
      expect(s.type).toBe('cron');
    });

    it('rejects invalid cron with wrong field count', () => {
      expect(() => parseSchedule('cron: * * *')).toThrow('Expected 5 fields');
    });
  });

  describe('parseCronField', () => {
    it('parses wildcard', () => {
      expect(parseCronField('*', 0, 59)).toHaveLength(60);
    });

    it('parses step', () => {
      const values = parseCronField('*/15', 0, 59);
      expect(values).toEqual([0, 15, 30, 45]);
    });

    it('parses exact value', () => {
      expect(parseCronField('30', 0, 59)).toEqual([30]);
    });

    it('parses range', () => {
      expect(parseCronField('1-5', 1, 31)).toEqual([1, 2, 3, 4, 5]);
    });

    it('rejects out-of-range value', () => {
      expect(() => parseCronField('60', 0, 59)).toThrow('Invalid cron value');
    });

    it('rejects invalid step', () => {
      expect(() => parseCronField('*/0', 0, 59)).toThrow('Invalid cron step');
    });
  });

  describe('time-of-day parsing', () => {
    it('parses single time', () => {
      const s = parseSchedule('at: 9:00');
      expect(s.type).toBe('time');
      expect(s.nextRunIn()).toBeGreaterThan(0);
    });

    it('parses multiple times', () => {
      const s = parseSchedule('at: 6:00,12:00,18:00');
      expect(s.type).toBe('time');
      expect(s.nextRunIn()).toBeGreaterThan(0);
    });

    it('rejects invalid time format', () => {
      expect(() => parseSchedule('at: 25:00')).toThrow('Invalid time');
    });

    it('rejects malformed time', () => {
      expect(() => parseSchedule('at: abc')).toThrow('Invalid time format');
    });
  });
});

// ── Config Validation ────────────────────────────────────────────────────────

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

  it('accepts a valid config', () => {
    const result = validateWatchConfig(validConfig);
    expect(result.watches).toHaveLength(1);
    expect(result.watches[0].id).toBe('inbox-watch');
    expect(result.watches[0].folder).toBe('Inbox'); // default for mail
  });

  it('rejects non-object config', () => {
    expect(() => validateWatchConfig(null)).toThrow('must be a JSON object');
  });

  it('rejects missing watches array', () => {
    expect(() => validateWatchConfig({})).toThrow('non-empty "watches" array');
  });

  it('rejects empty watches array', () => {
    expect(() => validateWatchConfig({ watches: [] })).toThrow('non-empty "watches" array');
  });

  it('rejects missing id', () => {
    expect(() => validateWatchConfig({
      watches: [{ account: 'work', resource: 'mail', schedule: '60s' }],
    })).toThrow('"id" is required');
  });

  it('rejects duplicate ids', () => {
    expect(() => validateWatchConfig({
      watches: [
        { id: 'dup', account: 'a', resource: 'mail', schedule: '60s' },
        { id: 'dup', account: 'b', resource: 'mail', schedule: '60s' },
      ],
    })).toThrow('duplicate id "dup"');
  });

  it('rejects missing account', () => {
    expect(() => validateWatchConfig({
      watches: [{ id: 'test', resource: 'mail', schedule: '60s' }],
    })).toThrow('"account" is required');
  });

  it('rejects invalid resource type', () => {
    expect(() => validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'contacts', schedule: '60s' }],
    })).toThrow('"resource" must be one of');
  });

  it('rejects invalid schedule', () => {
    expect(() => validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'mail', schedule: 'bad' }],
    })).toThrow();
  });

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

  it('defaults folder to Inbox for mail', () => {
    const result = validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'mail', schedule: '60s' }],
    });
    expect(result.watches[0].folder).toBe('Inbox');
  });

  it('preserves custom folder for mail', () => {
    const result = validateWatchConfig({
      watches: [{ id: 'test', account: 'work', resource: 'mail', folder: 'Sent', schedule: '60s' }],
    });
    expect(result.watches[0].folder).toBe('Sent');
  });

  it('accepts calendar resource', () => {
    const result = validateWatchConfig({
      watches: [{ id: 'cal-watch', account: 'work', resource: 'calendar', schedule: '5m' }],
    });
    expect(result.watches[0].resource).toBe('calendar');
  });
});

// ── Rule Evaluation ──────────────────────────────────────────────────────────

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
    it('matches exact email (case-insensitive)', () => {
      expect(matchesConditions(sampleMail, 'mail', { from: 'Alice@Example.COM' })).toBe(true);
    });

    it('rejects non-matching email', () => {
      expect(matchesConditions(sampleMail, 'mail', { from: 'bob@example.com' })).toBe(false);
    });
  });

  describe('from_contains', () => {
    it('matches substring in sender', () => {
      expect(matchesConditions(sampleMail, 'mail', { from_contains: 'alice' })).toBe(true);
    });

    it('matches case-insensitive substring', () => {
      expect(matchesConditions(sampleMail, 'mail', { from_contains: 'EXAMPLE' })).toBe(true);
    });

    it('rejects non-matching substring', () => {
      expect(matchesConditions(sampleMail, 'mail', { from_contains: 'bob' })).toBe(false);
    });
  });

  describe('subject_contains', () => {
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
    it('matches when true', () => {
      expect(matchesConditions(sampleMail, 'mail', { has_attachments: true })).toBe(true);
    });

    it('rejects when false', () => {
      expect(matchesConditions(sampleMail, 'mail', { has_attachments: false })).toBe(false);
    });
  });

  describe('is_read', () => {
    it('matches unread', () => {
      expect(matchesConditions(sampleMail, 'mail', { is_read: false })).toBe(true);
    });

    it('rejects read mismatch', () => {
      expect(matchesConditions(sampleMail, 'mail', { is_read: true })).toBe(false);
    });
  });

  describe('importance', () => {
    it('matches high importance', () => {
      expect(matchesConditions(sampleMail, 'mail', { importance: 'high' })).toBe(true);
    });

    it('rejects wrong importance', () => {
      expect(matchesConditions(sampleMail, 'mail', { importance: 'low' })).toBe(false);
    });
  });

  describe('multiple conditions AND together', () => {
    it('matches when all conditions are true', () => {
      expect(matchesConditions(sampleMail, 'mail', {
        from: 'alice@example.com',
        subject_contains: 'newsletter',
        has_attachments: true,
      })).toBe(true);
    });

    it('rejects when any condition fails', () => {
      expect(matchesConditions(sampleMail, 'mail', {
        from: 'alice@example.com',
        subject_contains: 'budget', // doesn't match
      })).toBe(false);
    });
  });

  describe('evaluateRules returns matched rules', () => {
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

    it('returns empty array when no rules match', () => {
      const rules = [
        { id: 'r1', conditions: { from: 'nobody@example.com' }, actions: [] },
      ];
      const matched = evaluateRules(sampleMail, 'mail', rules);
      expect(matched).toHaveLength(0);
    });

    it('returns empty array for empty rules list', () => {
      expect(evaluateRules(sampleMail, 'mail', [])).toEqual([]);
    });

    it('returns empty array for null rules', () => {
      expect(evaluateRules(sampleMail, 'mail', null)).toEqual([]);
    });
  });

  describe('calendar conditions', () => {
    const sampleEvent = {
      id: 'evt-456',
      subject: 'Sprint Planning Meeting',
      isCancelled: false,
      start: { dateTime: new Date(Date.now() + 10 * 60000).toISOString() },
    };

    it('matches subject_contains for calendar', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { subject_contains: 'sprint' })).toBe(true);
    });

    it('matches is_cancelled', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { is_cancelled: false })).toBe(true);
    });

    it('rejects wrong is_cancelled', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { is_cancelled: true })).toBe(false);
    });

    it('matches starts_within_minutes', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { starts_within_minutes: 15 })).toBe(true);
    });

    it('rejects starts_within_minutes when too far away', () => {
      expect(matchesConditions(sampleEvent, 'calendar', { starts_within_minutes: 5 })).toBe(false);
    });
  });
});

// ── Template Substitution ────────────────────────────────────────────────────

describe('substituteTemplateVars', () => {
  it('replaces basic variables', () => {
    const result = substituteTemplateVars('hello {{name}}', { name: 'world' });
    expect(result).toBe("hello 'world'");
  });

  it('replaces multiple variables', () => {
    const result = substituteTemplateVars('{{a}} and {{b}}', { a: 'x', b: 'y' });
    expect(result).toBe("'x' and 'y'");
  });

  it('replaces missing variables with empty string', () => {
    const result = substituteTemplateVars('hello {{missing}}', {});
    expect(result).toBe('hello ');
  });

  it('handles null values as empty string', () => {
    const result = substituteTemplateVars('val={{val}}', { val: null });
    expect(result).toBe('val=');
  });

  it('escapes special characters in values', () => {
    const result = substituteTemplateVars('echo {{msg}}', { msg: "it's a test" });
    expect(result).toBe("echo 'it'\\''s a test'");
  });

  it('returns template unchanged when no placeholders', () => {
    expect(substituteTemplateVars('no vars here', {})).toBe('no vars here');
  });
});

describe('shellEscape', () => {
  it('wraps in single quotes', () => {
    expect(shellEscape('hello')).toBe("'hello'");
  });

  it('escapes single quotes', () => {
    expect(shellEscape("it's")).toBe("'it'\\''s'");
  });

  it('handles empty string', () => {
    expect(shellEscape('')).toBe("''");
  });
});

// ── Event Data Normalization ─────────────────────────────────────────────────

describe('normalizeMailEventData', () => {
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

  it('handles missing fields gracefully', () => {
    const data = normalizeMailEventData({});
    expect(data.message_id).toBe('');
    expect(data.from).toBe('');
    expect(data.subject).toBe('');
  });
});

describe('normalizeCalendarEventData', () => {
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

// ── Action Execution ─────────────────────────────────────────────────────────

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
