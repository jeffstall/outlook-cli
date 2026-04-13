import { describe, it, expect } from 'vitest';
import { formatMailList, formatMailDetail, formatFolderList, formatEventList, formatEventDetail, formatCalendarList, formatContactList } from '../src/output/formatter.js';

// Helper to capture console.log output
function captureOutput(fn) {
  const logs = [];
  const originalLog = console.log;
  console.log = (...args) => logs.push(args.join(' '));
  fn();
  console.log = originalLog;
  return logs.join('\n');
}

describe('Mail List Formatter', () => {
  it('should handle empty message list', () => {
    const output = captureOutput(() => formatMailList([]));
    expect(output).toContain('No messages found');
  });

  it('should handle null message list', () => {
    const output = captureOutput(() => formatMailList(null));
    expect(output).toContain('No messages found');
  });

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

    const output = captureOutput(() => formatMailList(messages));
    expect(output).toContain('Alice');
    expect(output).toContain('Test Subject');
    expect(output).toContain('1 message(s)');
  });

  it('should handle messages with missing fields', () => {
    const messages = [{ id: 'msg-2' }];
    const output = captureOutput(() => formatMailList(messages));
    expect(output).toContain('(unknown)');
    expect(output).toContain('(no subject)');
  });

  it('should truncate long subjects', () => {
    const messages = [{
      id: 'msg-3',
      subject: 'A'.repeat(100),
      from: { emailAddress: { name: 'Bob', address: 'bob@example.com' } },
      receivedDateTime: '2026-01-15T10:00:00Z',
    }];

    const output = captureOutput(() => formatMailList(messages));
    expect(output).toContain('…');
  });
});

describe('Mail Detail Formatter', () => {
  it('should handle null message', () => {
    const output = captureOutput(() => formatMailDetail(null));
    expect(output).toContain('Message not found');
  });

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

    const output = captureOutput(() => formatMailDetail(msg));
    expect(output).toContain('Carol');
    expect(output).toContain('carol@example.com');
    expect(output).toContain('dave@example.com');
    expect(output).toContain('eve@example.com');
    expect(output).toContain('Important Email');
    expect(output).toContain('high');
    expect(output).toContain('Full email body content here.');
  });
});

describe('Folder List Formatter', () => {
  it('should handle empty folder list', () => {
    const output = captureOutput(() => formatFolderList([]));
    expect(output).toContain('No folders found');
  });

  it('should format folders with counts', () => {
    const folders = [{
      displayName: 'Inbox',
      unreadItemCount: 5,
      totalItemCount: 42,
      id: 'folder-id-1',
    }];

    const output = captureOutput(() => formatFolderList(folders));
    expect(output).toContain('Inbox');
    expect(output).toContain('5');
    expect(output).toContain('42');
  });
});

describe('Event List Formatter', () => {
  it('should handle empty event list', () => {
    const output = captureOutput(() => formatEventList([], 'Today'));
    expect(output).toContain('No events');
  });

  it('should format events', () => {
    const events = [{
      subject: 'Team Standup',
      start: { dateTime: '2026-01-15T09:00:00' },
      end: { dateTime: '2026-01-15T09:30:00' },
      location: { displayName: 'Room A' },
      isAllDay: false,
      isCancelled: false,
    }];

    const output = captureOutput(() => formatEventList(events, 'Today'));
    expect(output).toContain('Team Standup');
    expect(output).toContain('Room A');
    expect(output).toContain('1 event(s)');
  });

  it('should show all-day events', () => {
    const events = [{ subject: 'Holiday', isAllDay: true, start: {}, end: {} }];
    const output = captureOutput(() => formatEventList(events, 'Today'));
    expect(output).toContain('All day');
  });

  it('should show cancelled events', () => {
    const events = [{
      subject: 'Cancelled Meeting',
      isCancelled: true,
      start: { dateTime: '2026-01-15T14:00:00' },
      end: { dateTime: '2026-01-15T15:00:00' },
    }];
    const output = captureOutput(() => formatEventList(events, 'Today'));
    expect(output).toContain('[CANCELLED]');
  });
});

describe('Event Detail Formatter', () => {
  it('should handle null event', () => {
    const output = captureOutput(() => formatEventDetail(null));
    expect(output).toContain('Event not found');
  });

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

    const output = captureOutput(() => formatEventDetail(event));
    expect(output).toContain('Planning Session');
    expect(output).toContain('Board Room');
    expect(output).toContain('mgr@company.com');
    expect(output).toContain('a@co.com');
    expect(output).toContain('accepted');
    expect(output).toContain('busy');
  });
});

describe('Contact List Formatter', () => {
  it('should handle empty contacts', () => {
    const output = captureOutput(() => formatContactList([]));
    expect(output).toContain('No contacts found');
  });

  it('should format contacts', () => {
    const contacts = [{
      displayName: 'Alice Johnson',
      emailAddresses: [{ address: 'alice@company.com' }],
      companyName: 'Acme Corp',
      source: 'people',
    }];

    const output = captureOutput(() => formatContactList(contacts));
    expect(output).toContain('Alice Johnson');
    expect(output).toContain('alice@company.com');
    expect(output).toContain('Acme Corp');
  });
});
