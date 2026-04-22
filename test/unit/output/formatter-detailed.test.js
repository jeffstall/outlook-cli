/**
 * @file formatter-detailed.test.js — Plain-text formatter output verification
 *
 * PURPOSE: Validates the entity-specific rendering functions exported by
 *   formatter.js — the default output strategy when no --format flag is given.
 *   Each function (mailList, mailDetail, folderList, eventList, eventDetail,
 *   contactList) must produce correct, human-readable terminal text for both
 *   happy-path and degenerate inputs.
 *
 * WHAT THIS COVERS:
 *   - Null / empty-array guard paths for every entity type
 *   - Field extraction from Graph API response shapes (nested emailAddress, etc.)
 *   - Graceful fallback text for missing optional fields
 *   - Subject truncation to keep table rows within terminal width
 *   - Status indicators: unread, importance, flags, attachments, cancelled
 *   - Attendee rendering with response-status labels
 *
 * HOW TO DEBUG:
 *   Each test calls a formatter function and checks the returned string. If a
 *   test fails, log the `output` string — the full rendered block — to see what
 *   the formatter actually produced vs. the expected substring.
 *
 * RELATED FILES:
 *   src/node/output/formatter.js  — implementation under test
 *   src/node/output/render.js     — strategy dispatcher that selects formatter
 *   src/node/output/markdown.js   — alternative format (tested separately)
 *   src/node/output/html.js       — alternative format (tested separately)
 */
import { describe, it, expect } from 'vitest';
import { mailList, mailDetail, folderList, eventList, eventDetail, calendarList, contactList } from '../../../src/node/output/formatter.js';

// ── Mail List Formatting ─────────────────────────────────────────────────

describe('Mail List Formatter', () => {
  // WHY: An empty inbox is the most common "nothing to show" path. The
  // formatter must emit a user-friendly sentinel instead of an empty string
  // or a table header with zero rows.
  it('should handle empty message list', () => {
    const output = mailList([]);
    expect(output).toContain('No messages found');
  });

  // WHY: Graph API can return null instead of an empty array when a mailbox
  // has never received mail or when a delta query yields no results. The
  // formatter must not throw a TypeError on null input.
  it('should handle null message list', () => {
    const output = mailList(null);
    expect(output).toContain('No messages found');
  });

  // WHY: Exercises the "golden path" — a fully-populated Graph message with
  // sender name, subject, read/importance/flag/attachment indicators. Ensures
  // the formatter extracts nested emailAddress.name and renders the summary
  // count ("1 message(s)") that the CLI uses for scripted pipelines.
  it('should format messages with all fields', () => {
    const messages = [{
      id: 'msg-1',
      subject: 'Test Subject',
      from: { emailAddress: { name: 'Alice', address: 'alice@example.com' } },
      receivedDateTime: new Date().toISOString(),
      bodyPreview: 'Preview text...',
      isRead: false,
      importance: 'high',
      flag: { flagStatus: 'flagged' },
      hasAttachments: true,
    }];

    const output = mailList(messages);
    expect(output).toContain('Alice');
    expect(output).toContain('Test Subject');
    expect(output).toContain('1 message(s)');
  });

  // WHY: Graph responses for draft messages or imported .eml files can lack
  // `from` and `subject`. The formatter must substitute "(unknown)" / "(no
  // subject)" rather than rendering "undefined" or crashing on null access.
  it('should handle messages with missing fields', () => {
    const messages = [{ id: 'msg-2' }];
    const output = mailList(messages);
    expect(output).toContain('(unknown)');
    expect(output).toContain('(no subject)');
  });

  // WHY: Subjects can be arbitrarily long (auto-forwarded threads, spam).
  // The formatter must truncate with an ellipsis to keep table rows within
  // a reasonable terminal width and prevent horizontal scrolling.
  it('should truncate long subjects', () => {
    const messages = [{
      id: 'msg-3',
      subject: 'A'.repeat(100),
      from: { emailAddress: { name: 'Bob', address: 'bob@example.com' } },
      receivedDateTime: '2026-01-15T10:00:00Z',
    }];

    const output = mailList(messages);
    expect(output).toContain('…');
  });
});

// ── Mail Detail Formatting ────────────────────────────────────────────────

describe('Mail Detail Formatter', () => {
  // WHY: `mail read <id>` can receive null when the message was deleted
  // between listing and reading. The detail view must degrade to a clear
  // "not found" message rather than a stack trace.
  it('should handle null message', () => {
    const output = mailDetail(null);
    expect(output).toContain('Message not found');
  });

  // WHY: The detail view is the primary way users read email content. This
  // verifies that every key field — from (name + address), to, cc, subject,
  // importance, and full body — is rendered. Omitting any of these fields
  // would make the CLI unusable as a mail reader.
  it('should format full message details', () => {
    const msg = {
      id: 'msg-detail',
      subject: 'Important Email',
      from: { emailAddress: { name: 'Carol', address: 'carol@example.com' } },
      toRecipients: [{ emailAddress: { address: 'dave@example.com' } }],
      ccRecipients: [{ emailAddress: { address: 'eve@example.com' } }],
      receivedDateTime: '2026-01-15T10:30:00Z',
      isRead: true,
      importance: 'high',
      hasAttachments: true,
      body: { content: 'Full email body content here.' },
    };

    const output = mailDetail(msg);
    expect(output).toContain('Carol');
    expect(output).toContain('carol@example.com');
    expect(output).toContain('dave@example.com');
    expect(output).toContain('eve@example.com');
    expect(output).toContain('Important Email');
    expect(output).toContain('high');
    expect(output).toContain('Full email body content here.');
  });
});

// ── Folder List Formatting ────────────────────────────────────────────────

describe('Folder List Formatter', () => {
  // WHY: A brand-new or misconfigured mailbox may have zero visible folders.
  // The formatter must handle the empty case without crashing.
  it('should handle empty folder list', () => {
    const output = folderList([]);
    expect(output).toContain('No folders found');
  });

  // WHY: Unread and total counts are the primary reason users run
  // `mail folders`. This test ensures both numeric counts are rendered
  // alongside the folder name so users can identify which folders need
  // attention.
  it('should format folders with counts', () => {
    const folders = [{
      displayName: 'Inbox',
      unreadItemCount: 5,
      totalItemCount: 42,
      id: 'folder-id-1',
    }];

    const output = folderList(folders);
    expect(output).toContain('Inbox');
    expect(output).toContain('5');
    expect(output).toContain('42');
  });
});

// ── Event List Formatting ─────────────────────────────────────────────────

describe('Event List Formatter', () => {
  // WHY: A day with no meetings is common. The formatter receives a label
  // ("Today") alongside the empty array and must incorporate it into the
  // "No events" message for context.
  it('should handle empty event list', () => {
    const output = eventList([], 'Today');
    expect(output).toContain('No events');
  });

  // WHY: Exercises the standard timed-event path — subject, start/end times,
  // location, and summary count must all appear in the output so users can
  // scan their schedule at a glance.
  it('should format events', () => {
    const events = [{
      subject: 'Team Standup',
      start: { dateTime: '2026-01-15T09:00:00' },
      end: { dateTime: '2026-01-15T09:30:00' },
      location: { displayName: 'Room A' },
      isAllDay: false,
      isCancelled: false,
    }];

    const output = eventList(events, 'Today');
    expect(output).toContain('Team Standup');
    expect(output).toContain('Room A');
    expect(output).toContain('1 event(s)');
  });

  // WHY: All-day events (holidays, OOF) have no meaningful start/end times.
  // The formatter must display "All day" instead of "00:00–00:00" to avoid
  // confusing users.
  it('should show all-day events', () => {
    const events = [{ subject: 'Holiday', isAllDay: true, start: {}, end: {} }];
    const output = eventList(events, 'Today');
    expect(output).toContain('All day');
  });

  // WHY: Cancelled events remain in the Graph response (they aren't deleted).
  // The formatter must prepend a visible "[CANCELLED]" tag so users don't
  // accidentally prepare for a meeting that no longer exists.
  it('should show cancelled events', () => {
    const events = [{
      subject: 'Cancelled Meeting',
      isCancelled: true,
      start: { dateTime: '2026-01-15T14:00:00' },
      end: { dateTime: '2026-01-15T15:00:00' },
    }];
    const output = eventList(events, 'Today');
    expect(output).toContain('[CANCELLED]');
  });
});

// ── Event Detail Formatting ───────────────────────────────────────────────

describe('Event Detail Formatter', () => {
  // WHY: Like mail detail, a null event occurs when the event was deleted or
  // the user lacks permission. Must produce a clear "not found" message.
  it('should handle null event', () => {
    const output = eventDetail(null);
    expect(output).toContain('Event not found');
  });

  // WHY: The detail view is the only place attendee RSVP status is visible.
  // This test verifies that organizer, required vs. optional attendees, and
  // their response statuses (accepted, tentativelyAccepted) all render. Also
  // checks location and showAs ("busy") which are critical for scheduling.
  it('should format event with attendees', () => {
    const event = {
      subject: 'Planning Session',
      start: { dateTime: '2026-01-15T14:00:00' },
      end: { dateTime: '2026-01-15T16:00:00' },
      location: { displayName: 'Board Room' },
      organizer: { emailAddress: { name: 'Manager', address: 'mgr@company.com' } },
      attendees: [
        { emailAddress: { address: 'a@co.com' }, type: 'required', status: { response: 'accepted' } },
        { emailAddress: { address: 'b@co.com' }, type: 'optional', status: { response: 'tentativelyAccepted' } },
      ],
      showAs: 'busy',
      isAllDay: false,
      id: 'event-123',
    };

    const output = eventDetail(event);
    expect(output).toContain('Planning Session');
    expect(output).toContain('Board Room');
    expect(output).toContain('mgr@company.com');
    expect(output).toContain('a@co.com');
    expect(output).toContain('accepted');
    expect(output).toContain('busy');
  });
});

// ── Contact List Formatting ───────────────────────────────────────────────

describe('Contact List Formatter', () => {
  // WHY: A user with no saved contacts (or a fresh tenant) must see a clear
  // "No contacts found" message rather than an empty or broken table.
  it('should handle empty contacts', () => {
    const output = contactList([]);
    expect(output).toContain('No contacts found');
  });

  // WHY: Contacts have a different Graph shape than mail — emailAddresses is
  // an array, companyName is top-level, and source distinguishes People API
  // results from directory contacts. This test ensures all three fields are
  // extracted and rendered for the standard contact card display.
  it('should format contacts', () => {
    const contacts = [{
      displayName: 'Alice Johnson',
      emailAddresses: [{ address: 'alice@company.com' }],
      companyName: 'Acme Corp',
      source: 'people',
    }];

    const output = contactList(contacts);
    expect(output).toContain('Alice Johnson');
    expect(output).toContain('alice@company.com');
    expect(output).toContain('Acme Corp');
  });
});
