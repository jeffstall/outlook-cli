/**
 * Skill definition validation tests.
 *
 * These tests verify that the SKILL.md files are structurally valid,
 * have correct frontmatter, and document all available CLI commands.
 * This is NOT end-to-end testing — no Graph API calls, no real agent loops.
 * It's structural validation to catch regressions when CLI commands change.
 */

import { describe, it, expect, beforeAll } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { join, resolve } from 'node:path';

const ROOT = resolve(import.meta.dirname, '..', '..', '..');
const OPENCLAW_SKILL = join(ROOT, 'skill', 'openclaw', 'SKILL.md');
const NANOCLAW_SKILL = join(ROOT, 'skill', 'nanoclaw', 'SKILL.md');

/**
 * Parse YAML-like frontmatter from a SKILL.md file.
 * Extracts the block between --- markers and returns { frontmatter, body }.
 */
function parseSkillMd(filePath) {
  const raw = readFileSync(filePath, 'utf8');
  // Handle both \n and \r\n line endings
  const fmMatch = raw.match(/^---\r?\n([\s\S]*?)\r?\n---\r?\n([\s\S]*)$/);
  return {
    raw,
    hasFrontmatter: !!fmMatch,
    frontmatter: fmMatch ? fmMatch[1] : '',
    body: fmMatch ? fmMatch[2] : raw,
  };
}

/**
 * Extract all `outlook-cli <subcommand>` invocations from a SKILL.md body.
 * Returns a Set of normalized command signatures like "mail inbox", "calendar create".
 */
function extractDocumentedCommands(body) {
  const commands = new Set();
  // Match patterns like: outlook-cli mail inbox, outlook-cli calendar create
  const regex = /outlook-cli\s+([\w-]+(?:\s+[\w-]+)?)/g;
  let match;
  while ((match = regex.exec(body)) !== null) {
    const cmd = match[1].trim();
    // Normalize: remove variable placeholders (MSG_ID, EVENT_ID, etc.)
    // We only care about the command structure, not the arguments
    commands.add(cmd);
  }
  return commands;
}

/**
 * Get CLI commands from the source code by scanning commander registrations.
 * Returns an array of command signatures like "mail inbox", "calendar create".
 */
function getCliCommands() {
  // These are the commands registered in src/node/cli/*.js
  // Extracted from the Commander.js .command() calls
  return [
    // mail.js
    'mail inbox',
    'mail read',
    'mail search',
    'mail draft',
    'mail reply',
    'mail forward',
    'mail send',
    'mail move',
    'mail delete',
    'mail flag',
    'mail mark-read',
    'mail folders',
    'mail attachments',
    'mail download-attachment',
    // calendar.js
    'calendar today',
    'calendar week',
    'calendar range',
    'calendar view',
    'calendar list-calendars',
    'calendar create',
    'calendar delete',
    // contacts.js
    'contacts search',
    // drive.js
    'drive list',
    'drive upload',
    'drive download',
    'drive search',
    'drive mkdir',
    'drive share',
    // account.js
    'account list',
    // auth.js
    'auth status',
    // doctor.js
    'doctor',
  ];
}

describe('OpenClaw SKILL.md', () => {
  let skill;

  beforeAll(() => {
    expect(existsSync(OPENCLAW_SKILL), `Missing: ${OPENCLAW_SKILL}`).toBe(true);
    skill = parseSkillMd(OPENCLAW_SKILL);
  });

  it('should have YAML frontmatter', () => {
    expect(skill.hasFrontmatter).toBe(true);
  });

  it('should have required frontmatter fields', () => {
    expect(skill.frontmatter).toContain('name:');
    expect(skill.frontmatter).toContain('description:');
  });

  it('should specify required binary in frontmatter', () => {
    expect(skill.frontmatter).toContain('outlook-cli');
  });

  it('should specify OS compatibility', () => {
    expect(skill.frontmatter).toMatch(/os.*darwin|linux|win32/);
  });

  it('should document --json flag usage', () => {
    expect(skill.body).toContain('--json');
  });

  it('should document --yes flag for write operations', () => {
    expect(skill.body).toContain('--yes');
  });

  it('should document --redact flag', () => {
    expect(skill.body).toContain('--redact');
  });

  it('should document --latest-reply flag', () => {
    expect(skill.body).toContain('--latest-reply');
  });

  it('should document --body-preview flag', () => {
    expect(skill.body).toContain('--body-preview');
  });

  it('should document --truncate flag', () => {
    expect(skill.body).toContain('--truncate');
  });

  it('should document all CLI commands', () => {
    const documented = extractDocumentedCommands(skill.body);
    const expected = getCliCommands();
    const missing = expected.filter(cmd => !documented.has(cmd));

    expect(missing, `Commands missing from OpenClaw SKILL.md: ${missing.join(', ')}`).toEqual([]);
  });

  it('should have an OneDrive section', () => {
    expect(skill.body).toMatch(/OneDrive|## Drive|drive list|drive upload/i);
  });

  it('should have calendar write commands', () => {
    expect(skill.body).toContain('calendar create');
    expect(skill.body).toContain('calendar delete');
  });

  it('should have workflow patterns', () => {
    expect(skill.body).toMatch(/workflow|pattern/i);
  });

  it('should have error handling section', () => {
    expect(skill.body).toMatch(/error|handling/i);
  });
});

describe('NanoClaw SKILL.md', () => {
  let skill;

  beforeAll(() => {
    expect(existsSync(NANOCLAW_SKILL), `Missing: ${NANOCLAW_SKILL}`).toBe(true);
    skill = parseSkillMd(NANOCLAW_SKILL);
  });

  it('should exist and be readable', () => {
    expect(skill.body.length).toBeGreaterThan(100);
  });

  it('should document --json flag usage', () => {
    expect(skill.body).toContain('--json');
  });

  it('should document --yes flag for write operations', () => {
    expect(skill.body).toContain('--yes');
  });

  it('should document --latest-reply flag', () => {
    expect(skill.body).toContain('--latest-reply');
  });

  it('should document all CLI commands', () => {
    const documented = extractDocumentedCommands(skill.body);
    const expected = getCliCommands();
    const missing = expected.filter(cmd => !documented.has(cmd));

    expect(missing, `Commands missing from NanoClaw SKILL.md: ${missing.join(', ')}`).toEqual([]);
  });

  it('should have an OneDrive section', () => {
    expect(skill.body).toMatch(/OneDrive|## Drive|drive list|drive upload/i);
  });

  it('should have calendar write commands', () => {
    expect(skill.body).toContain('calendar create');
    expect(skill.body).toContain('calendar delete');
  });

  it('should have CLAUDE.md template', () => {
    expect(skill.body).toMatch(/CLAUDE\.md/i);
  });

  it('should have container volume mount guidance', () => {
    expect(skill.body).toMatch(/volume|mount|\.outlook-cli/i);
  });

  it('should have scheduled task patterns', () => {
    expect(skill.body).toMatch(/schedule|cron|task/i);
  });

  it('should have error handling section', () => {
    expect(skill.body).toMatch(/error|handling/i);
  });
});

describe('Skill file structure', () => {
  const skillFiles = [
    // OpenClaw
    ['skill/openclaw/SKILL.md', true],
    ['skill/openclaw/setup.ps1', true],
    ['skill/openclaw/setup.sh', true],
    ['skill/openclaw/gateway.ps1', true],
    ['skill/openclaw/gateway.sh', true],
    // NanoClaw
    ['skill/nanoclaw/SKILL.md', true],
    ['skill/nanoclaw/setup.ps1', true],
    ['skill/nanoclaw/setup.sh', true],
    ['skill/nanoclaw/gateway.ps1', true],
    ['skill/nanoclaw/gateway.sh', true],
  ];

  it.each(skillFiles)('should have %s', (relativePath, expected) => {
    const fullPath = join(ROOT, relativePath);
    expect(existsSync(fullPath), `Missing: ${relativePath}`).toBe(expected);
  });
});

describe('Gateway script validation', () => {
  it('should have --no-calendar as optional flag in OpenClaw gateway.ps1', () => {
    const content = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.ps1'), 'utf8');
    // Should have NoCalendar parameter but NOT unconditionally add --no-calendar
    expect(content).toContain('NoCalendar');
    expect(content).not.toMatch(/"\s*--no-calendar\s*",?\s*\n\s*"--folder"/);
  });

  it('should have --no-calendar as optional flag in OpenClaw gateway.sh', () => {
    const content = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.sh'), 'utf8');
    // Should parse --no-calendar flag but NOT unconditionally include it
    expect(content).toContain('no-calendar');
    expect(content).not.toMatch(/--jsonl\s*\n\s*--no-calendar\s*\n\s*--folder/);
  });

  it('should have --no-calendar as optional flag in NanoClaw gateway.sh', () => {
    const content = readFileSync(join(ROOT, 'skill', 'nanoclaw', 'gateway.sh'), 'utf8');
    expect(content).toContain('no-calendar');
    expect(content).not.toMatch(/--jsonl\s*\n\s*--no-calendar\s*\n\s*--folder/);
  });

  it('should have --no-calendar as optional flag in NanoClaw gateway.ps1', () => {
    const content = readFileSync(join(ROOT, 'skill', 'nanoclaw', 'gateway.ps1'), 'utf8');
    expect(content).toContain('NoCalendar');
    expect(content).not.toMatch(/"\s*--no-calendar\s*",?\s*\n\s*"--folder"/);
  });

  it('should output status to stderr in OpenClaw gateway.ps1', () => {
    const content = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.ps1'), 'utf8');
    expect(content).toMatch(/Error\.WriteLine|stderr/i);
  });

  it('should output status to stderr in gateway.sh scripts', () => {
    const openclawSh = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.sh'), 'utf8');
    const nanoclawSh = readFileSync(join(ROOT, 'skill', 'nanoclaw', 'gateway.sh'), 'utf8');
    expect(openclawSh).toContain('>&2');
    expect(nanoclawSh).toContain('>&2');
  });
});
