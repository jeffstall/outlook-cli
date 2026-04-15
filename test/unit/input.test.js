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

describe('loadInput', () => {
  it('returns empty object when no file specified', async () => {
    const result = await loadInput(undefined);
    expect(result).toEqual({});
  });

  it('returns empty object for null', async () => {
    const result = await loadInput(null);
    expect(result).toEqual({});
  });

  it('loads and parses a JSON file', async () => {
    const filePath = join(testDir, 'test.json');
    const data = { to: 'bob@example.com', subject: 'Hello', body: 'Hi there' };
    writeFileSync(filePath, JSON.stringify(data));

    const result = await loadInput(filePath);
    expect(result).toEqual(data);
  });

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

  it('throws on invalid JSON', async () => {
    const filePath = join(testDir, 'bad.json');
    writeFileSync(filePath, '{ not valid json }}}');

    await expect(loadInput(filePath)).rejects.toThrow('Invalid JSON');
  });

  it('throws on missing file', async () => {
    await expect(loadInput(join(testDir, 'nonexistent.json'))).rejects.toThrow();
  });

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

describe('mergeInput', () => {
  it('returns JSON input when no CLI overrides', () => {
    const json = { to: 'bob@example.com', subject: 'Hello' };
    const result = mergeInput(json, {});
    expect(result).toEqual(json);
  });

  it('CLI options override JSON values', () => {
    const json = { to: 'bob@example.com', subject: 'Hello', top: 10 };
    const cli = { subject: 'Override Subject', top: 50 };
    const result = mergeInput(json, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('Override Subject');
    expect(result.top).toBe(50);
  });

  it('undefined CLI values do not override JSON', () => {
    const json = { to: 'bob@example.com', subject: 'Hello' };
    const cli = { to: undefined, subject: undefined, body: undefined };
    const result = mergeInput(json, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('Hello');
    expect(result.body).toBeUndefined();
  });

  it('CLI adds new fields not in JSON', () => {
    const json = { to: 'bob@example.com' };
    const cli = { subject: 'New Subject', body: 'New Body' };
    const result = mergeInput(json, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('New Subject');
    expect(result.body).toBe('New Body');
  });

  it('handles empty JSON input', () => {
    const cli = { to: 'bob@example.com', subject: 'Test' };
    const result = mergeInput({}, cli);
    expect(result.to).toBe('bob@example.com');
    expect(result.subject).toBe('Test');
  });

  it('handles boolean values correctly', () => {
    const json = { unread: true, top: 10 };
    const cli = { unread: false };
    const result = mergeInput(json, cli);
    expect(result.unread).toBe(false);
    expect(result.top).toBe(10);
  });
});

describe('resolveBody', () => {
  it('returns empty content when no body or bodyFile', async () => {
    const result = await resolveBody({});
    expect(result.content).toBe('');
    expect(result.contentType).toBe('Text');
  });

  it('returns inline body text', async () => {
    const result = await resolveBody({ body: 'Hello world' });
    expect(result.content).toBe('Hello world');
    expect(result.contentType).toBe('Text');
  });

  it('reads body from a text file', async () => {
    const filePath = join(testDir, 'body.txt');
    writeFileSync(filePath, 'This is the email body from a file.');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content).toBe('This is the email body from a file.');
    expect(result.contentType).toBe('Text');
  });

  it('reads body from an HTML file and auto-detects content type', async () => {
    const filePath = join(testDir, 'body.html');
    writeFileSync(filePath, '<h1>Hello</h1><p>World</p>');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content).toBe('<h1>Hello</h1><p>World</p>');
    expect(result.contentType).toBe('HTML');
  });

  it('auto-detects .htm extension', async () => {
    const filePath = join(testDir, 'body.htm');
    writeFileSync(filePath, '<p>Content</p>');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.contentType).toBe('HTML');
  });

  it('respects explicit bodyContentType over auto-detection', async () => {
    const filePath = join(testDir, 'template.html');
    writeFileSync(filePath, 'Plain text despite .html extension');

    const result = await resolveBody({ bodyFile: filePath, bodyContentType: 'Text' });
    expect(result.contentType).toBe('Text');
    expect(result.content).toBe('Plain text despite .html extension');
  });

  it('bodyFile takes precedence over inline body', async () => {
    const filePath = join(testDir, 'file-body.txt');
    writeFileSync(filePath, 'Content from file');

    const result = await resolveBody({ body: 'Inline content', bodyFile: filePath });
    expect(result.content).toBe('Content from file');
  });

  it('handles large file content', async () => {
    const filePath = join(testDir, 'large.txt');
    const largeContent = 'A'.repeat(100_000);
    writeFileSync(filePath, largeContent);

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content.length).toBe(100_000);
  });

  it('handles unicode content in files', async () => {
    const filePath = join(testDir, 'unicode.txt');
    writeFileSync(filePath, '你好世界 🌍 مرحبا');

    const result = await resolveBody({ bodyFile: filePath });
    expect(result.content).toBe('你好世界 🌍 مرحبا');
  });

  it('throws on missing bodyFile', async () => {
    await expect(resolveBody({ bodyFile: '/nonexistent/path.txt' })).rejects.toThrow();
  });
});
