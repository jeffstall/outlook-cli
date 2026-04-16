import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { render, resolveFormat, writeOutput } from '../../../src/node/output/render.js';
import * as markdown from '../../../src/node/output/markdown.js';
import * as html from '../../../src/node/output/html.js';
import { readFileSync, mkdirSync, rmSync } from 'fs';
import { join } from 'path';
import { tmpdir } from 'os';

const testDir = join(tmpdir(), 'outlook-cli-render-test-' + Date.now());

beforeEach(() => { mkdirSync(testDir, { recursive: true }); });
afterEach(() => { rmSync(testDir, { recursive: true, force: true }); });

const sampleMessages = [
  {
    id: 'msg-1', subject: 'Hello World',
    from: { emailAddress: { name: 'Alice', address: 'alice@example.com' } },
    receivedDateTime: '2026-01-15T10:00:00Z', isRead: false,
  },
  {
    id: 'msg-2', subject: 'Meeting Notes',
    from: { emailAddress: { name: 'Bob', address: 'bob@example.com' } },
    receivedDateTime: '2026-01-15T14:00:00Z', isRead: true,
  },
];

const sampleMessage = {
  id: 'msg-detail', subject: 'Important Email',
  from: { emailAddress: { name: 'Carol', address: 'carol@example.com' } },
  toRecipients: [{ emailAddress: { address: 'dave@example.com' } }],
  ccRecipients: [{ emailAddress: { address: 'eve@example.com' } }],
  receivedDateTime: '2026-01-15T10:30:00Z',
  isRead: true, importance: 'high', hasAttachments: true,
  body: { content: 'Full body content.' },
};

const sampleEvents = [
  {
    subject: 'Standup', isAllDay: false,
    start: { dateTime: '2026-01-15T09:00:00' },
    end: { dateTime: '2026-01-15T09:30:00' },
    location: { displayName: 'Room A' },
  },
];

const sampleEvent = {
  id: 'evt-1', subject: 'Planning',
  start: { dateTime: '2026-01-15T14:00:00' },
  end: { dateTime: '2026-01-15T16:00:00' },
  location: { displayName: 'Board Room' },
  organizer: { emailAddress: { name: 'Manager', address: 'mgr@co.com' } },
  attendees: [{ emailAddress: { address: 'a@co.com' }, type: 'required', status: { response: 'accepted' } }],
  showAs: 'busy', isAllDay: false,
};

const sampleFolders = [
  { displayName: 'Inbox', unreadItemCount: 5, totalItemCount: 42, id: 'fld-1' },
];

const sampleContacts = [
  { displayName: 'Alice', emailAddresses: [{ address: 'alice@co.com' }], companyName: 'Acme', source: 'people' },
];

// ── resolveFormat ──

describe('resolveFormat', () => {
  it('defaults to text', () => {
    expect(resolveFormat({})).toBe('text');
  });

  it('returns json when --json flag set', () => {
    expect(resolveFormat({ json: true })).toBe('json');
  });

  it('returns explicit format', () => {
    expect(resolveFormat({ format: 'markdown' })).toBe('markdown');
    expect(resolveFormat({ format: 'html' })).toBe('html');
  });

  it('--format overrides --json', () => {
    expect(resolveFormat({ format: 'html', json: true })).toBe('html');
  });
});

// ── render dispatch ──

describe('render', () => {
  it('renders JSON format', () => {
    const result = render(sampleMessages, 'mailList', 'json');
    const parsed = JSON.parse(result);
    expect(parsed).toHaveLength(2);
    expect(parsed[0].subject).toBe('Hello World');
  });

  it('renders text format for mailList', () => {
    const result = render(sampleMessages, 'mailList', 'text');
    expect(result).toContain('Alice');
    expect(result).toContain('Hello World');
    expect(result).toContain('2 message(s)');
  });

  it('renders markdown format for mailList', () => {
    const result = render(sampleMessages, 'mailList', 'markdown');
    expect(result).toContain('|');
    expect(result).toContain('Alice');
    expect(result).toContain('Hello World');
  });

  it('renders html format for mailList', () => {
    const result = render(sampleMessages, 'mailList', 'html');
    expect(result).toContain('<table>');
    expect(result).toContain('Alice');
    expect(result).toContain('Hello World');
  });

  it('falls back to text for unknown format', () => {
    const result = render(sampleMessages, 'mailList', 'unknown_format');
    expect(result).toContain('Alice');
  });

  it('falls back to generic for unknown entity type', () => {
    const result = render({ foo: 'bar' }, 'unknownEntity', 'text');
    expect(result).toContain('foo');
    expect(result).toContain('bar');
  });

  it('passes extra arg to renderer', () => {
    const result = render(sampleEvents, 'eventList', 'text', 'My Title');
    expect(result).toContain('My Title');
  });
});

// ── writeOutput ──

describe('writeOutput', () => {
  it('writes to file when outputFile specified', async () => {
    const filePath = join(testDir, 'output.txt');
    await writeOutput('Hello, world!', filePath);
    const content = readFileSync(filePath, 'utf-8');
    expect(content).toBe('Hello, world!\n');
  });

  it('writes JSON to file', async () => {
    const filePath = join(testDir, 'output.json');
    const json = JSON.stringify({ id: 'test' }, null, 2);
    await writeOutput(json, filePath);
    const parsed = JSON.parse(readFileSync(filePath, 'utf-8'));
    expect(parsed.id).toBe('test');
  });

  it('writes markdown to file', async () => {
    const filePath = join(testDir, 'output.md');
    const md = render(sampleMessages, 'mailList', 'markdown');
    await writeOutput(md, filePath);
    const content = readFileSync(filePath, 'utf-8');
    expect(content).toContain('|');
    expect(content).toContain('Alice');
  });

  it('writes HTML to file', async () => {
    const filePath = join(testDir, 'output.html');
    const h = render(sampleMessages, 'mailList', 'html');
    await writeOutput(h, filePath);
    const content = readFileSync(filePath, 'utf-8');
    expect(content).toContain('<table>');
  });
});

// ── Markdown format ──

describe('Markdown renderers', () => {
  it('mailList renders markdown table', () => {
    const result = markdown.mailList(sampleMessages);
    expect(result).toContain('| From |');
    expect(result).toContain('|---|');
    expect(result).toContain('Alice');
    expect(result).toContain('●');
    expect(result).toContain('*2 message(s)*');
  });

  it('mailList handles empty', () => {
    expect(markdown.mailList([])).toBe('No messages found.');
  });

  it('mailDetail renders headers and body', () => {
    const result = markdown.mailDetail(sampleMessage);
    expect(result).toContain('## Important Email');
    expect(result).toContain('carol@example.com');
    expect(result).toContain('dave@example.com');
    expect(result).toContain('Full body content.');
    expect(result).toContain('`msg-detail`');
  });

  it('eventList renders markdown table', () => {
    const result = markdown.eventList(sampleEvents, 'Today');
    expect(result).toContain('## 📅 Today');
    expect(result).toContain('Standup');
    expect(result).toContain('Room A');
  });

  it('eventDetail renders with attendees', () => {
    const result = markdown.eventDetail(sampleEvent);
    expect(result).toContain('## Planning');
    expect(result).toContain('### Attendees');
    expect(result).toContain('a@co.com');
    expect(result).toContain('accepted');
  });

  it('folderList renders markdown table', () => {
    const result = markdown.folderList(sampleFolders);
    expect(result).toContain('| Folder |');
    expect(result).toContain('Inbox');
    expect(result).toContain('5');
  });

  it('contactList renders markdown table', () => {
    const result = markdown.contactList(sampleContacts);
    expect(result).toContain('| Name |');
    expect(result).toContain('Alice');
    expect(result).toContain('alice@co.com');
  });

  it('generic wraps objects in code block', () => {
    const result = markdown.generic({ id: 123 });
    expect(result).toContain('```json');
    expect(result).toContain('"id": 123');
  });
});

// ── HTML format ──

describe('HTML renderers', () => {
  it('mailList renders HTML table', () => {
    const result = html.mailList(sampleMessages);
    expect(result).toContain('<table>');
    expect(result).toContain('<th>From</th>');
    expect(result).toContain('Alice');
    expect(result).toContain('2 message(s)');
  });

  it('mailList handles empty', () => {
    expect(html.mailList([])).toContain('<p>No messages found.</p>');
  });

  it('mailDetail renders dl and body', () => {
    const result = html.mailDetail(sampleMessage);
    expect(result).toContain('<h2>Important Email</h2>');
    expect(result).toContain('<dl>');
    expect(result).toContain('carol@example.com');
    expect(result).toContain('Full body content.');
  });

  it('mailDetail escapes HTML entities', () => {
    const msg = { ...sampleMessage, subject: '<script>alert("xss")</script>' };
    const result = html.mailDetail(msg);
    expect(result).not.toContain('<script>');
    expect(result).toContain('&lt;script&gt;');
  });

  it('eventList renders HTML table', () => {
    const result = html.eventList(sampleEvents, 'Today');
    expect(result).toContain('<h2>📅 Today</h2>');
    expect(result).toContain('<table>');
    expect(result).toContain('Standup');
  });

  it('eventDetail renders with attendees', () => {
    const result = html.eventDetail(sampleEvent);
    expect(result).toContain('<h2>Planning</h2>');
    expect(result).toContain('<h3>Attendees</h3>');
    expect(result).toContain('a@co.com');
  });

  it('folderList renders HTML table', () => {
    const result = html.folderList(sampleFolders);
    expect(result).toContain('<th>Folder</th>');
    expect(result).toContain('Inbox');
  });

  it('contactList renders HTML table', () => {
    const result = html.contactList(sampleContacts);
    expect(result).toContain('<th>Name</th>');
    expect(result).toContain('Alice');
  });

  it('generic escapes content', () => {
    const result = html.generic('<b>bold</b>');
    expect(result).toContain('&lt;b&gt;');
  });
});
