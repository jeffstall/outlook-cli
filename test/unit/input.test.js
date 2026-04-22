/**
 * Tests for the --input <file> CLI feature (src/node/input.js).
 *
 * PURPOSE
 *   Validates JSON parameter file loading, CLI-flag-over-JSON merging, and
 *   body-content resolution — the three stages of input handling that let
 *   users script complex mail/calendar commands from saved JSON files.
 *
 * WHAT'S TESTED
 *   - loadInput:   reads/parses JSON files; rejects invalid JSON and missing
 *                  files; handles null/undefined paths, arrays, and nested
 *                  structures (drafts with to/cc/bcc/bodyFile, calendar
 *                  events with attendees).
 *   - mergeInput:  ensures CLI flags always override JSON values while
 *                  leaving unset (undefined) flags alone; covers booleans,
 *                  new-field additions, and empty-JSON edge cases.
 *   - resolveBody: resolves email body from inline text or bodyFile; auto-
 *                  detects HTML content type from .html/.htm extensions;
 *                  lets explicit bodyContentType win; bodyFile beats inline
 *                  body; handles large files, unicode, and missing files.
 *
 * HOW TO DEBUG
 *   npx vitest run test/unit/input.test.js          # run this file only
 *   npx vitest run -t "CLI options override"         # run one test by name
 *   Tests write temp files to an OS-level tmpdir cleaned up in afterEach.
 *
 * RELATED FILES
 *   - src/node/input.js         — module under test
 *   - src/node/cli/mail.js      — uses loadInput/mergeInput for
 *                                 `mail send --input params.json`
 *   - src/node/cli/calendar.js  — uses loadInput for
 *                                 `calendar create --input event.json`
 */

import { describe, it, expect, beforeEach, afterEach } from 'vitest';
import { loadInput, mergeInput, resolveBody } from '../../src/node/input.js';
import { writeFileSync, mkdirSync, rmSync } from 'fs';
import { join } from 'path';
import { tmpdir } from 'os';

const testDir = join(tmpdir(), 'outlook-cli-input-test-' + Date.now());

beforeEach(() => {
  mkdirSync(testDir, { recursive: true });
});

afterEach(() => {
  rmSync(testDir, { recursive: true, force: true });
});

// ── loadInput ────────────────────────────────────────────────────────────
describe('loadInput', () => {
  // WHY: Commander.js passes undefined when --input is omitted; loadInput
  // must return {} so downstream mergeInput always receives an object.
  it('returns empty object when no file specified', async () => {
    const result = await loadInput(undefined);
    expect(result).toEqual({});
  });

  // WHY: null is another "no file" sentinel; same contract as undefined.
  it('returns empty object for null', async () => {
    const result = await loadInput(null);
    expect(result).toEqual({});
  });

  // WHY: core happy path — proves the file is read, parsed, and returned
  // as a plain object with all original keys intact.
  it('loads and parses a JSON file', async () => {
    const filePath = join(testDir, 'test.json');
    const data = { to: 'bob@example.com', subject: 'Hello', body: 'Hi there' };
    writeFileSync(filePath, JSON.stringify(data));

    const result = await loadInput(filePath);
    expect(result).toEqual(data);
  });

  // WHY: to/cc/bcc are arrays in the Graph API; loadInput must preserve
  // them as arrays rather than flattening or stringifying.
  it('loads JSON with arrays', async () => {
    const filePath = join(testDir, 'array.json');
    const data = {
      to: ['bob@example.com', 'carol@example.com'],
      cc: ['dave@example.com'],
      subject: 'Team update',
    };
    writeFileSync(filePath, JSON.stringify(data));

    const result = await loadInput(filePath);
    expect(result.to).toEqual(['bob@example.com', 'carol@example.com']);
    expect(result.cc).toEqual(['dave@example.com']);
  });

  // WHY: malformed JSON must produce a clear "Invalid JSON" error so the
  // user knows the file is corrupt, not a mysterious downstream failure.
  it('throws on invalid JSON', async () => {
    const filePath = join(testDir, 'bad.json');
    writeFileSync(filePath, '{ not valid json }}}');

    await expect(loadInput(filePath)).rejects.toThrow('Invalid JSON');
  });

  // WHY: a typo in --input path should fail fast rather than silently
  // returning {} and sending an incomplete email.
  it('throws on missing file', async () => {
    await expect(loadInput(join(testDir, 'nonexistent.json'))).rejects.toThrow();
  });

  // WHY: real-world drafts combine to/cc/bcc, bodyFile, bodyContentType,
  // and importance — this verifies all nested fields survive round-trip.
  it('loads a complex draft JSON input', async () => {
    const filePath = join(testDir, 'draft.json');
    const data = {
      to: ['alice@example.com'],
      cc: ['bob@example.com'],
      bcc: ['carol@example.com'],
      subject: 'Project Update',
      bodyFile: '/path/to/email-body.html',
      bodyContentType: 'HTML',
      importance: 'high',
    };
    writeFileSync(filePath, JSON.stringify(data, null, 2));

    const result = await loadInput(filePath);
    expect(result.to).toEqual(['alice@example.com']);
    expect(result.bodyFile).toBe('/path/to/email-body.html');
    expect(result.bodyContentType).toBe('HTML');
    expect(result.importance).toBe('high');
  });

  // WHY: calendar events have their own shape (start/end/timezone/
  // attendees); loadInput must be entity-agnostic and preserve any
  // valid JSON structure.
  it('loads calendar create JSON input', async () => {
    const filePath = join(testDir, 'event.json');
    const data = {
      subject: 'Team Standup',
      start: '2026-01-15T09:00:00',
      end: '2026-01-15T09:30:00',
      timezone: 'America/Los_Angeles',
      location: 'Room A',
      attendees: ['alice@example.com', 'bob@example.com'],
      body: 'Weekly sync meeting',
    };
    writeFileSync(filePath, JSON.stringify(data));

    const result = await loadInput(filePath);
    expect(result.subject).toBe('Team Standup');
    expect(result.attendees).toHaveLength(2);
  });
});

// ── mergeInput ───────────────────────────────────────────────────────────
describe('mergeInput', () => {
  // WHY: when a user provides --input but no CLI flags, the JSON file
  // should drive all parameters without modification.
  it('returns JSON input when no CLI overrides', () => {
    const json = { to: 'bob@example.com', subject: 'Hello' };
    const result = mergeInput(json, {});
    expect(result).toEqual(json);
  });

  // WHY: the core merge contract — CLI flags must always win so users
  // can override a saved template on the fly (e.g., --subject "Urgent").
  it('CLI options override JSON values', () => {
    const json = { to: 'bob@example.com', subject: 'Hello', top: 10 };
    const cli = { subject: 'Override Subject', top: 50 };
    const result = mergeInput(json, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('Override Subject');
    expect(result.top).toBe(50);
  });

  // WHY: Commander.js sets omitted flags to undefined; these must NOT
  // clobber JSON values, or every unspecified flag would erase its
  // JSON counterpart.
  it('undefined CLI values do not override JSON', () => {
    const json = { to: 'bob@example.com', subject: 'Hello' };
    const cli = { to: undefined, subject: undefined, body: undefined };
    const result = mergeInput(json, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('Hello');
    expect(result.body).toBeUndefined();
  });

  // WHY: CLI flags can introduce fields absent from the JSON file
  // (e.g., adding --body when the JSON only had "to").
  it('CLI adds new fields not in JSON', () => {
    const json = { to: 'bob@example.com' };
    const cli = { subject: 'New Subject', body: 'New Body' };
    const result = mergeInput(json, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('New Subject');
    expect(result.body).toBe('New Body');
  });

  // WHY: loadInput returns {} when --input is omitted; mergeInput must
  // still work correctly with an empty JSON object.
  it('handles empty JSON input', () => {
    const cli = { to: 'bob@example.com', subject: 'Test' };
    const result = mergeInput({}, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('Test');
  });

  // WHY: false is a valid override (e.g., --no-unread); a naïve
  // truthiness check would skip it, so we verify falsy values win.
  it('handles boolean values correctly', () => {
    const json = { unread: true, top: 10 };
    const cli = { unread: false };
    const result = mergeInput(json, cli);
    expect(result.unread).toBe(false);
    expect(result.top).toBe(10);
  });
});

// ── resolveBody ──────────────────────────────────────────────────────────
describe('resolveBody', () => {
  // WHY: creating a draft with no body is valid; resolveBody must return
  // a safe default (empty string + Text) so Graph API calls don't break.
  it('returns empty content when no body or bodyFile', async () => {
    const result = await resolveBody({});
    expect(result.content).toBe('');
    expect(result.contentType).toBe('Text');
  });

  // WHY: simplest usage — user passes --body "Hello world" with no file.
  it('returns inline body text', async () => {
    const result = await resolveBody({ body: 'Hello world' });
    expect(result.content).toBe('Hello world');
    expect(result.contentType).toBe('Text');
  });

  // WHY: bodyFile lets users maintain email templates as files;
  // a .txt file should default to Text content type.
  it('reads body from a text file', async () => {
    const filePath = join(testDir, 'body.txt');
    writeFileSync(filePath, 'This is the email body from a file.');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content).toBe('This is the email body from a file.');
    expect(result.contentType).toBe('Text');
  });

  // WHY: .html extension triggers auto-detection so users don't need to
  // pass --body-content-type HTML alongside every HTML template file.
  it('reads body from an HTML file and auto-detects content type', async () => {
    const filePath = join(testDir, 'body.html');
    writeFileSync(filePath, '<h1>Hello</h1><p>World</p>');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content).toBe('<h1>Hello</h1><p>World</p>');
    expect(result.contentType).toBe('HTML');
  });

  // WHY: .htm is a common legacy extension; auto-detection must handle
  // both .html and .htm identically.
  it('auto-detects .htm extension', async () => {
    const filePath = join(testDir, 'body.htm');
    writeFileSync(filePath, '<p>Content</p>');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.contentType).toBe('HTML');
  });

  // WHY: an explicit --body-content-type Text must override the .html
  // extension's auto-detection — user intent trumps heuristics.
  it('respects explicit bodyContentType over auto-detection', async () => {
    const filePath = join(testDir, 'template.html');
    writeFileSync(filePath, 'Plain text despite .html extension');

    const result = await resolveBody({ bodyFile: filePath, bodyContentType: 'Text' });
    expect(result.contentType).toBe('Text');
    expect(result.content).toBe('Plain text despite .html extension');
  });

  // WHY: when both body and bodyFile are provided (e.g., JSON has body
  // but also specifies bodyFile), the file wins — documented precedence.
  it('bodyFile takes precedence over inline body', async () => {
    const filePath = join(testDir, 'file-body.txt');
    writeFileSync(filePath, 'Content from file');

    const result = await resolveBody({ body: 'Inline content', bodyFile: filePath });
    expect(result.content).toBe('Content from file');
  });

  // WHY: newsletter-style HTML bodies can be 100 KB+; ensure no
  // truncation or buffer-size limit in the read path.
  it('handles large file content', async () => {
    const filePath = join(testDir, 'large.txt');
    const largeContent = 'A'.repeat(100_000);
    writeFileSync(filePath, largeContent);

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content.length).toBe(100_000);
  });

  // WHY: email bodies often contain CJK, emoji, or Arabic text;
  // the file must be read as UTF-8 without mojibake.
  it('handles unicode content in files', async () => {
    const filePath = join(testDir, 'unicode.txt');
    writeFileSync(filePath, '你好世界 🌍 مرحبا');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content).toBe('你好世界 🌍 مرحبا');
  });

  // WHY: a bad bodyFile path should fail loudly rather than silently
  // sending an email with no body content.
  it('throws on missing bodyFile', async () => {
    await expect(resolveBody({ bodyFile: '/nonexistent/path.txt' })).rejects.toThrow();
  });
});
