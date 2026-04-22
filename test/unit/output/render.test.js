/**
 * @file render.test.js — Output Strategy-pattern dispatcher and format renderers
 *
 * PURPOSE:
 *   Validates the render pipeline that converts Graph API response objects into
 *   user-facing output. The dispatcher (render.js) selects a format pipeline
 *   (text → formatter.js, markdown → markdown.js, html → html.js, json →
 *   JSON.stringify) and an entity-specific renderer within that pipeline
 *   (mailList, mailDetail, eventList, etc.). These tests ensure the routing
 *   logic, fallback behavior, file-writing, and each format's per-entity
 *   renderers all produce correct output.
 *
 * WHAT THIS FILE COVERS:
 *   1. resolveFormat() — CLI flag → format-string resolution, including
 *      precedence between --json and --format flags.
 *   2. render() — Strategy dispatch: format × entity-type matrix, fallback
 *      paths for unknown formats and entity types, extra-arg forwarding.
 *   3. writeOutput() — File persistence for --output flag (text, JSON, md, HTML).
 *   4. Markdown renderers — Per-entity markdown table/heading generation,
 *      empty-list handling, and generic JSON code-block fallback.
 *   5. HTML renderers — Per-entity HTML table/dl generation, XSS entity
 *      escaping, and generic content escaping.
 *
 * HOW TO DEBUG:
 *   npx vitest run test/unit/output/render.test.js --reporter=verbose
 *   For a single test:
 *     npx vitest run -t "falls back to text for unknown format"
 *   If a format renderer fails, check whether the entity-type function name
 *   in the format module matches the string passed to render() (e.g.
 *   'mailList' must exist as an export in markdown.js / html.js).
 *
 * RELATED FILES:
 *   src/node/output/render.js      — dispatcher under test (resolveFormat,
 *                                     render, writeOutput)
 *   src/node/output/formatter.js   — text-format entity renderers
 *   src/node/output/markdown.js    — markdown-format entity renderers
 *   src/node/output/html.js        — HTML-format entity renderers (with escaping)
 */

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

// ── Shared test fixtures ─────────────────────────────────────────────────────
// Minimal Graph API response shapes covering the fields each renderer reads.
// Two messages (one read, one unread) exercise the unread indicator (●) logic.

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

// Detail message includes to/cc/importance/attachments/body — the full set of
// fields that mailDetail renderers must handle.
const sampleMessage = {
  id: 'msg-detail', subject: 'Important Email',
  from: { emailAddress: { name: 'Carol', address: 'carol@example.com' } },
  toRecipients: [{ emailAddress: { address: 'dave@example.com' } }],
  ccRecipients: [{ emailAddress: { address: 'eve@example.com' } }],
  receivedDateTime: '2026-01-15T10:30:00Z',
  isRead: true, importance: 'high', hasAttachments: true,
  body: { content: 'Full body content.' },
};

// Single event with location — eventList renderers must show time range and venue.
const sampleEvents = [
  {
    subject: 'Standup', isAllDay: false,
    start: { dateTime: '2026-01-15T09:00:00' },
    end: { dateTime: '2026-01-15T09:30:00' },
    location: { displayName: 'Room A' },
  },
];

// Detail event with organizer, attendees, and showAs — exercises the attendee
// table/list rendering in eventDetail.
const sampleEvent = {
  id: 'evt-1', subject: 'Planning',
  start: { dateTime: '2026-01-15T14:00:00' },
  end: { dateTime: '2026-01-15T16:00:00' },
  location: { displayName: 'Board Room' },
  organizer: { emailAddress: { name: 'Manager', address: 'mgr@co.com' } },
  attendees: [{ emailAddress: { address: 'a@co.com' }, type: 'required', status: { response: 'accepted' } }],
  showAs: 'busy', isAllDay: false,
};

// Folder with unread count — folderList must surface unread vs total counts.
const sampleFolders = [
  { displayName: 'Inbox', unreadItemCount: 5, totalItemCount: 42, id: 'fld-1' },
];

// Contact with People API source — contactList must handle emailAddresses array.
const sampleContacts = [
  { displayName: 'Alice', emailAddresses: [{ address: 'alice@co.com' }], companyName: 'Acme', source: 'people' },
];

// ── resolveFormat — CLI flag → format-string resolution ──────────────────────

describe('resolveFormat', () => {
  // WHY: With no flags at all, the CLI must default to plain text so piping to
  // other tools (grep, awk) works without requiring an explicit --format flag.
  it('defaults to text', () => {
    expect(resolveFormat({})).toBe('text');
  });

  // WHY: The --json shorthand flag is a convenience alias for --format json.
  // Must resolve to 'json' so render() takes the JSON.stringify path.
  it('returns json when --json flag set', () => {
    expect(resolveFormat({ json: true })).toBe('json');
  });

  // WHY: --format accepts arbitrary strings ('markdown', 'html') and must
  // pass them through verbatim so the dispatcher can route to the right module.
  it('returns explicit format', () => {
    expect(resolveFormat({ format: 'markdown' })).toBe('markdown');
    expect(resolveFormat({ format: 'html' })).toBe('html');
  });

  // WHY: When both --format and --json are present, --format must win. This
  // prevents confusing output when a user sets --json in a config file but
  // passes --format html on the command line.
  it('--format overrides --json', () => {
    expect(resolveFormat({ format: 'html', json: true })).toBe('html');
  });
});

// ── render — Strategy dispatch (format × entity-type matrix) ─────────────────

describe('render', () => {
  // WHY: JSON path bypasses all per-entity renderers and uses JSON.stringify.
  // Verifies the dispatcher short-circuits correctly and produces parseable JSON.
  it('renders JSON format', () => {
    const result = render(sampleMessages, 'mailList', 'json');
    const parsed = JSON.parse(result);
    expect(parsed).toHaveLength(2);
    expect(parsed[0].subject).toBe('Hello World');
  });

  // WHY: Text format routes through formatter.js. Checks that the dispatcher
  // selects the correct module AND the mailList renderer includes sender name,
  // subject, and count summary.
  it('renders text format for mailList', () => {
    const result = render(sampleMessages, 'mailList', 'text');
    expect(result).toContain('Alice');
    expect(result).toContain('Hello World');
    expect(result).toContain('2 message(s)');
  });

  // WHY: Verifies the dispatcher routes 'markdown' format to markdown.js and
  // that its mailList renderer produces pipe-delimited table syntax.
  it('renders markdown format for mailList', () => {
    const result = render(sampleMessages, 'mailList', 'markdown');
    expect(result).toContain('|');
    expect(result).toContain('Alice');
    expect(result).toContain('Hello World');
  });

  // WHY: Verifies the dispatcher routes 'html' format to html.js and that its
  // mailList renderer wraps output in <table> elements.
  it('renders html format for mailList', () => {
    const result = render(sampleMessages, 'mailList', 'html');
    expect(result).toContain('<table>');
    expect(result).toContain('Alice');
    expect(result).toContain('Hello World');
  });

  // WHY: Users may typo a format name. The dispatcher must degrade gracefully
  // to text rather than throwing, so CLI output is never silently empty.
  it('falls back to text for unknown format', () => {
    const result = render(sampleMessages, 'mailList', 'unknown_format');
    expect(result).toContain('Alice');
  });

  // WHY: If a new Graph API response type is added but its renderer isn't
  // implemented yet, the dispatcher must fall back to a generic JSON-dump
  // renderer rather than crashing.
  it('falls back to generic for unknown entity type', () => {
    const result = render({ foo: 'bar' }, 'unknownEntity', 'text');
    expect(result).toContain('foo');
    expect(result).toContain('bar');
  });

  // WHY: Some renderers accept an extra argument (e.g. eventList takes a title
  // string for the section heading). The dispatcher must forward this 4th arg
  // through to the entity renderer.
  it('passes extra arg to renderer', () => {
    const result = render(sampleEvents, 'eventList', 'text', 'My Title');
    expect(result).toContain('My Title');
  });
});

// ── writeOutput — File persistence for --output flag ─────────────────────────

describe('writeOutput', () => {
  // WHY: writeOutput is the --output flag implementation. Verifies the basic
  // path: content is written to the specified file with a trailing newline.
  it('writes to file when outputFile specified', async () => {
    const filePath = join(testDir, 'output.txt');
    await writeOutput('Hello, world!', filePath);
    const content = readFileSync(filePath, 'utf-8');
    expect(content).toBe('Hello, world!\n');
  });

  // WHY: JSON output must survive a write→read round-trip without corruption.
  // Verifies no extra whitespace or encoding issues break JSON.parse.
  it('writes JSON to file', async () => {
    const filePath = join(testDir, 'output.json');
    const json = JSON.stringify({ id: 'test' }, null, 2);
    await writeOutput(json, filePath);
    const parsed = JSON.parse(readFileSync(filePath, 'utf-8'));
    expect(parsed.id).toBe('test');
  });

  // WHY: End-to-end check: render() → writeOutput() → readFileSync. Ensures
  // the markdown table pipe characters survive the write without mangling.
  it('writes markdown to file', async () => {
    const filePath = join(testDir, 'output.md');
    const md = render(sampleMessages, 'mailList', 'markdown');
    await writeOutput(md, filePath);
    const content = readFileSync(filePath, 'utf-8');
    expect(content).toContain('|');
    expect(content).toContain('Alice');
  });

  // WHY: HTML output may contain angle brackets and entities. Verifies the
  // file write preserves HTML structure so the file is directly viewable.
  it('writes HTML to file', async () => {
    const filePath = join(testDir, 'output.html');
    const h = render(sampleMessages, 'mailList', 'html');
    await writeOutput(h, filePath);
    const content = readFileSync(filePath, 'utf-8');
    expect(content).toContain('<table>');
  });
});

// ── Markdown format — per-entity renderer coverage ───────────────────────────

describe('Markdown renderers', () => {
  // WHY: The mailList table must include column headers, a separator row, data
  // cells, the unread indicator (●), and a count footer. This validates the
  // complete structural contract of the markdown mail table.
  it('mailList renders markdown table', () => {
    const result = markdown.mailList(sampleMessages);
    expect(result).toContain('| From |');
    expect(result).toContain('|---|');
    expect(result).toContain('Alice');
    expect(result).toContain('●');
    expect(result).toContain('*2 message(s)*');
  });

  // WHY: An empty inbox must produce a human-friendly "No messages" string, not
  // an empty table or a crash from iterating zero items.
  it('mailList handles empty', () => {
    expect(markdown.mailList([])).toBe('No messages found.');
  });

  // WHY: mailDetail must render subject as an h2, from/to/cc addresses, the
  // body content, and the message ID (used for reply/forward commands). This
  // validates the full detail view contract.
  it('mailDetail renders headers and body', () => {
    const result = markdown.mailDetail(sampleMessage);
    expect(result).toContain('## Important Email');
    expect(result).toContain('carol@example.com');
    expect(result).toContain('dave@example.com');
    expect(result).toContain('Full body content.');
    expect(result).toContain('`msg-detail`');
  });

  // WHY: eventList accepts a title string (e.g. "Today", "This Week") rendered
  // as a section heading. Verifies the title, event subject, and location all
  // appear in the markdown table output.
  it('eventList renders markdown table', () => {
    const result = markdown.eventList(sampleEvents, 'Today');
    expect(result).toContain('## 📅 Today');
    expect(result).toContain('Standup');
    expect(result).toContain('Room A');
  });

  // WHY: The attendee list is a critical detail for calendar events. Verifies
  // the renderer produces an Attendees subsection with email and RSVP status.
  it('eventDetail renders with attendees', () => {
    const result = markdown.eventDetail(sampleEvent);
    expect(result).toContain('## Planning');
    expect(result).toContain('### Attendees');
    expect(result).toContain('a@co.com');
    expect(result).toContain('accepted');
  });

  // WHY: Folder list must surface unread count — this is the primary signal
  // users check when running `outlook-cli mail folders`.
  it('folderList renders markdown table', () => {
    const result = markdown.folderList(sampleFolders);
    expect(result).toContain('| Folder |');
    expect(result).toContain('Inbox');
    expect(result).toContain('5');
  });

  // WHY: Contacts must render name, email, and company. Verifies the markdown
  // table includes proper column headers and the email from the array field.
  it('contactList renders markdown table', () => {
    const result = markdown.contactList(sampleContacts);
    expect(result).toContain('| Name |');
    expect(result).toContain('Alice');
    expect(result).toContain('alice@co.com');
  });

  // WHY: When no entity-specific renderer exists, generic must wrap the data in
  // a fenced JSON code block so markdown viewers render it with syntax
  // highlighting.
  it('generic wraps objects in code block', () => {
    const result = markdown.generic({ id: 123 });
    expect(result).toContain('```json');
    expect(result).toContain('"id": 123');
  });
});

// ── HTML format — per-entity renderer + XSS escaping coverage ────────────────

describe('HTML renderers', () => {
  // WHY: HTML mailList must produce a well-formed table with <th> headers and
  // a count footer. Parallel to the markdown mailList test but for HTML output.
  it('mailList renders HTML table', () => {
    const result = html.mailList(sampleMessages);
    expect(result).toContain('<table>');
    expect(result).toContain('<th>From</th>');
    expect(result).toContain('Alice');
    expect(result).toContain('2 message(s)');
  });

  // WHY: Empty list must produce a <p> placeholder, not an empty <table> — an
  // empty table renders as invisible whitespace in browsers.
  it('mailList handles empty', () => {
    expect(html.mailList([])).toContain('<p>No messages found.</p>');
  });

  // WHY: mailDetail uses a <dl> (definition list) for headers and a separate
  // section for body content. Verifies the structural contract matches what
  // CSS in HTML export files expects.
  it('mailDetail renders dl and body', () => {
    const result = html.mailDetail(sampleMessage);
    expect(result).toContain('<h2>Important Email</h2>');
    expect(result).toContain('<dl>');
    expect(result).toContain('carol@example.com');
    expect(result).toContain('Full body content.');
  });

  // WHY: SECURITY — email subjects can contain user-controlled HTML. If the
  // renderer fails to escape angle brackets, a <script> tag in a subject line
  // would execute in any browser viewing the exported HTML file (stored XSS).
  it('mailDetail escapes HTML entities', () => {
    const msg = { ...sampleMessage, subject: '<script>alert("xss")</script>' };
    const result = html.mailDetail(msg);
    expect(result).not.toContain('<script>');
    expect(result).toContain('&lt;script&gt;');
  });

  // WHY: Verifies the HTML event table includes the emoji-prefixed title
  // heading, table structure, and event subject data.
  it('eventList renders HTML table', () => {
    const result = html.eventList(sampleEvents, 'Today');
    expect(result).toContain('<h2>📅 Today</h2>');
    expect(result).toContain('<table>');
    expect(result).toContain('Standup');
  });

  // WHY: Attendees in HTML use an <h3> subsection. Verifies the heading
  // hierarchy (h2 for event, h3 for attendees) and attendee email rendering.
  it('eventDetail renders with attendees', () => {
    const result = html.eventDetail(sampleEvent);
    expect(result).toContain('<h2>Planning</h2>');
    expect(result).toContain('<h3>Attendees</h3>');
    expect(result).toContain('a@co.com');
  });

  // WHY: Verifies folder list uses <th> column headers so the table is
  // accessible and renders correctly in email clients that support HTML.
  it('folderList renders HTML table', () => {
    const result = html.folderList(sampleFolders);
    expect(result).toContain('<th>Folder</th>');
    expect(result).toContain('Inbox');
  });

  // WHY: Contact HTML table must include <th>Name</th> header and render the
  // display name — parallel to the markdown contactList test.
  it('contactList renders HTML table', () => {
    const result = html.contactList(sampleContacts);
    expect(result).toContain('<th>Name</th>');
    expect(result).toContain('Alice');
  });

  // WHY: SECURITY — the generic fallback must escape arbitrary HTML tags to
  // prevent injection. Verifies that raw <b> tags are entity-escaped.
  it('generic escapes content', () => {
    const result = html.generic('<b>bold</b>');
    expect(result).toContain('&lt;b&gt;');
  });
});
