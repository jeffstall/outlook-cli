/**
 * Skill definition validation tests.
 *
 * PURPOSE:
 *   Verify that the SKILL.md files are structurally valid, have correct
 *   frontmatter, and document ALL available CLI commands. This is the
 *   automated safety net that catches regressions when someone adds a
 *   new CLI command but forgets to document it in the skill files.
 *
 * WHY THIS FILE EXISTS:
 *   SKILL.md files are the LLM's instruction manual for driving outlook-cli.
 *   If a command is missing from SKILL.md, the agent literally doesn't know
 *   it exists — it can't use features it can't see. Conversely, if SKILL.md
 *   documents a command that doesn't exist, the agent will try to use it and
 *   fail. These tests ensure the SKILL.md files stay in sync with the CLI.
 *
 * WHAT'S TESTED:
 *   - OpenClaw SKILL.md: YAML frontmatter structure, required fields, CLI
 *     flag documentation, command coverage, section presence
 *   - NanoClaw SKILL.md: Same command coverage + NanoClaw-specific sections
 *     (scheduled tasks, CLAUDE.md template, container mounts)
 *   - File structure: All expected files exist (SKILL.md, setup scripts,
 *     gateway scripts for both platforms)
 *   - Gateway scripts: --no-calendar is optional (not hardcoded), stderr
 *     output for status messages
 *
 * HOW TO DEBUG FAILURES:
 *   - "Commands missing from SKILL.md": You added a new CLI command in
 *     src/node/cli/*.js but didn't document it. Add the command to the
 *     relevant section of skill/openclaw/SKILL.md AND skill/nanoclaw/SKILL.md.
 *     Then update getCliCommands() below if you added a new command.
 *   - "Missing file": A required skill file doesn't exist. Check the
 *     skillFiles array to see what's expected.
 *   - "Frontmatter field missing": The YAML frontmatter in OpenClaw SKILL.md
 *     is missing a required field (name, description, etc.)
 *   - "Gateway --no-calendar": A gateway script has --no-calendar hardcoded
 *     instead of as an optional parameter. Calendar events should be
 *     included by default.
 *
 * MAINTAINING THIS FILE:
 *   When you add a new CLI command (e.g., `mail archive`):
 *   1. Add the command to getCliCommands() below
 *   2. Document the command in BOTH SKILL.md files
 *   3. Run this test — it will fail until step 2 is complete
 *
 * RELATED FILES:
 *   - skill/openclaw/SKILL.md, skill/nanoclaw/SKILL.md (files under test)
 *   - src/node/cli/*.js (Commander.js registrations — source of truth for commands)
 *   - agents/MAKING-CHANGES.md "Skill Integration Maintenance" section
 */

import { describe, it, expect, beforeAll } from 'vitest';
import { readFileSync, existsSync } from 'node:fs';
import { join, resolve } from 'node:path';

// ── PATH CONSTANTS ──────────────────────────────────────────────────
// WHY resolve from import.meta.dirname: This gives us the test file's
// directory regardless of where vitest is invoked from. We then walk
// up 3 levels to reach the repo root.
const ROOT = resolve(import.meta.dirname, '..', '..', '..');
const OPENCLAW_SKILL = join(ROOT, 'skill', 'openclaw', 'SKILL.md');
const NANOCLAW_SKILL = join(ROOT, 'skill', 'nanoclaw', 'SKILL.md');

// ── HELPER: Parse SKILL.md frontmatter ──────────────────────────────
// WHY custom parser instead of a YAML library: SKILL.md frontmatter is
// simple key-value pairs. Adding a full YAML parser dependency just for
// tests would be overkill. This regex handles the common cases.
//
// CRLF EDGE CASE: Windows git checkouts may have \r\n line endings.
// The regex uses \r?\n to handle both Unix and Windows line endings.
// If this breaks, check git's core.autocrlf setting.
//
// RETURNS: { raw, hasFrontmatter, frontmatter (YAML string), body (markdown) }
function parseSkillMd(filePath) {
  const raw = readFileSync(filePath, 'utf8');
  // WHY \r?\n: Windows line endings would prevent the regex from matching
  // if we only used \n. This was a real bug caught during initial testing.
  const fmMatch = raw.match(/^---\r?\n([\s\S]*?)\r?\n---\r?\n([\s\S]*)$/);
  return {
    raw,
    hasFrontmatter: !!fmMatch,
    frontmatter: fmMatch ? fmMatch[1] : '',
    body: fmMatch ? fmMatch[2] : raw,
  };
}

// ── HELPER: Extract documented commands from SKILL.md body ──────────
// WHY regex-based extraction: We scan the markdown body for patterns
// like "outlook-cli mail inbox" and "outlook-cli calendar create".
// This gives us the set of commands that the LLM agent can see.
//
// NORMALIZATION: We only capture the command structure (e.g., "mail read"),
// not arguments (MSG_ID, --json). This is because the test cares about
// WHICH commands are documented, not how they're documented.
//
// RETURNS: Set of normalized command signatures like "mail inbox", "calendar create"
function extractDocumentedCommands(body) {
  const commands = new Set();
  // WHY this regex pattern: Matches "outlook-cli" followed by one or two
  // words (the command and optional subcommand). Stops at the first
  // non-word character or space, so arguments aren't captured.
  const regex = /outlook-cli\s+([\w-]+(?:\s+[\w-]+)?)/g;
  let match;
  while ((match = regex.exec(body)) !== null) {
    const cmd = match[1].trim();
    commands.add(cmd);
  }
  return commands;
}

// ── HELPER: Get all CLI commands from source ────────────────────────
// WHY a hardcoded list instead of dynamic extraction: Parsing Commander.js
// registrations dynamically would require importing the CLI modules, which
// would trigger side effects (auth checks, config loading). A hardcoded
// list is simpler and just as reliable — when you add a command, you must
// update this list (and the test failure reminds you to update SKILL.md).
//
// MAINTENANCE: When adding a new CLI command:
//   1. Register it in src/node/cli/{module}.js
//   2. Add it to this list
//   3. Document it in BOTH SKILL.md files
//   4. Run this test to verify all three are in sync
//
// IF THIS LIST IS OUT OF DATE: Compare against the actual Commander.js
// registrations by searching for `.command('...')` in src/node/cli/*.js:
//   grep -n "\.command(" src/node/cli/*.js
function getCliCommands() {
  return [
    // ── mail.js ─────────────────────────────────────────────────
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
    // ── calendar.js ─────────────────────────────────────────────
    'calendar today',
    'calendar week',
    'calendar range',
    'calendar view',
    'calendar list-calendars',
    'calendar create',
    'calendar delete',
    // ── contacts.js ─────────────────────────────────────────────
    'contacts search',
    // ── drive.js ─────────────────────────────────────────────────
    'drive list',
    'drive upload',
    'drive download',
    'drive search',
    'drive mkdir',
    'drive share',
    // ── account.js ───────────────────────────────────────────────
    'account list',
    // ── auth.js ──────────────────────────────────────────────────
    'auth status',
    // ── doctor.js ────────────────────────────────────────────────
    'doctor',
  ];
}

// ═══════════════════════════════════════════════════════════════════════
// OpenClaw SKILL.md Tests
// ═══════════════════════════════════════════════════════════════════════
// WHY SEPARATE FROM NANOCLAW: OpenClaw has YAML frontmatter (for ClawHub
// publishing metadata) while NanoClaw doesn't. The frontmatter tests
// only apply to OpenClaw.

describe('OpenClaw SKILL.md', () => {
  let skill;

  beforeAll(() => {
    // Guard: fail fast with a clear message if the file is missing
    expect(existsSync(OPENCLAW_SKILL), `Missing: ${OPENCLAW_SKILL}`).toBe(true);
    skill = parseSkillMd(OPENCLAW_SKILL);
  });

  // ── FRONTMATTER STRUCTURE ─────────────────────────────────────────
  // WHY: ClawHub and OpenClaw skill loader parse the YAML frontmatter
  // to extract metadata (name, description, requirements). Without
  // valid frontmatter, the skill won't load in OpenClaw.

  it('should have YAML frontmatter', () => {
    // IF THIS FAILS: The --- markers at the top of SKILL.md are missing
    // or malformed. Check that the file starts with --- on line 1.
    expect(skill.hasFrontmatter).toBe(true);
  });

  it('should have required frontmatter fields', () => {
    // WHY both name and description: OpenClaw displays these in the
    // skill browser and ClawHub registry. Missing either field makes
    // the skill impossible to find or understand.
    expect(skill.frontmatter).toContain('name:');
    expect(skill.frontmatter).toContain('description:');
  });

  it('should specify required binary in frontmatter', () => {
    // WHY: The `requires.bins` field tells OpenClaw to check for the
    // outlook-cli binary at load time. Without this, the skill loads
    // but fails at runtime when it tries to execute commands.
    expect(skill.frontmatter).toContain('outlook-cli');
  });

  it('should specify OS compatibility', () => {
    // WHY: Prevents the skill from loading on unsupported platforms
    // where outlook-cli isn't available. Currently supports all three.
    expect(skill.frontmatter).toMatch(/os.*darwin|linux|win32/);
  });

  // ── CRITICAL CLI FLAGS ────────────────────────────────────────────
  // WHY test for specific flags: These flags control how the agent
  // interacts with the CLI. If any is missing from SKILL.md, the agent
  // won't know to use it, leading to suboptimal behavior.

  it('should document --json flag usage', () => {
    // WHY --json: Without this, the agent gets human-readable text
    // instead of structured data it can parse programmatically.
    // Every agent interaction MUST use --json.
    expect(skill.body).toContain('--json');
  });

  it('should document --yes flag for write operations', () => {
    // WHY --yes: Write commands (send, delete, move) have interactive
    // confirmation prompts that hang in non-TTY agent contexts.
    // --yes suppresses these prompts. Without it, the agent hangs.
    expect(skill.body).toContain('--yes');
  });

  it('should document --redact flag', () => {
    // WHY --redact: Agents handling PII (emails, phone numbers) should
    // redact sensitive data before logging or sending to external services.
    expect(skill.body).toContain('--redact');
  });

  it('should document --latest-reply flag', () => {
    // WHY --latest-reply: This is the single most important flag for
    // token efficiency. Without it, the agent reads entire email threads
    // (5x content for a 5-message thread). With it, only the latest reply.
    expect(skill.body).toContain('--latest-reply');
  });

  it('should document --body-preview flag', () => {
    // WHY --body-preview: Lets the agent scan inbox efficiently by
    // reading only the first ~255 chars of each email before deciding
    // whether to read the full body.
    expect(skill.body).toContain('--body-preview');
  });

  it('should document --truncate flag', () => {
    // WHY --truncate: Limits body length for emails that are too long
    // even with --latest-reply (e.g., newsletters, automated reports).
    expect(skill.body).toContain('--truncate');
  });

  // ── COMMAND COVERAGE ──────────────────────────────────────────────
  // WHY: The most important test in this file. Ensures every CLI
  // command is documented. If a developer adds a new command but
  // doesn't update SKILL.md, this test fails with a clear message
  // listing exactly which commands are missing.
  //
  // IF THIS FAILS: You probably added a new command in src/node/cli/*.js.
  // Steps to fix:
  //   1. Add the command to getCliCommands() above
  //   2. Document the command in skill/openclaw/SKILL.md
  //   3. Document the command in skill/nanoclaw/SKILL.md
  //   4. Re-run this test
  it('should document all CLI commands', () => {
    const documented = extractDocumentedCommands(skill.body);
    const expected = getCliCommands();
    const missing = expected.filter(cmd => !documented.has(cmd));

    // The error message includes the exact list of missing commands,
    // making it immediately actionable.
    expect(missing, `Commands missing from OpenClaw SKILL.md: ${missing.join(', ')}`).toEqual([]);
  });

  // ── SECTION PRESENCE ──────────────────────────────────────────────
  // WHY: Each section represents a category of functionality that the
  // agent needs to know about. Missing a section means the agent has
  // a blind spot for that entire feature area.

  it('should have an OneDrive section', () => {
    // WHY: OneDrive commands were added after the initial skill and
    // are easy to forget. This catches the omission.
    expect(skill.body).toMatch(/OneDrive|## Drive|drive list|drive upload/i);
  });

  it('should have calendar write commands', () => {
    // WHY: Calendar CRUD is essential for scheduling agents. Read-only
    // calendar was documented first; create/delete were added later.
    expect(skill.body).toContain('calendar create');
    expect(skill.body).toContain('calendar delete');
  });

  it('should have workflow patterns', () => {
    // WHY: Workflow patterns teach the agent HOW to combine commands
    // for real tasks. Without them, the agent uses commands in
    // isolation instead of building multi-step workflows.
    expect(skill.body).toMatch(/workflow|pattern/i);
  });

  it('should have error handling section', () => {
    // WHY: Without error handling guidance, the agent retries blindly
    // or gives up on recoverable errors. The error table maps specific
    // errors to specific recovery actions.
    expect(skill.body).toMatch(/error|handling/i);
  });
});

// ═══════════════════════════════════════════════════════════════════════
// NanoClaw SKILL.md Tests
// ═══════════════════════════════════════════════════════════════════════
// WHY SEPARATE TESTS: NanoClaw has no frontmatter (plain markdown) but
// has additional sections (scheduled tasks, CLAUDE.md template, container
// volume mounts) that OpenClaw doesn't need.

describe('NanoClaw SKILL.md', () => {
  let skill;

  beforeAll(() => {
    expect(existsSync(NANOCLAW_SKILL), `Missing: ${NANOCLAW_SKILL}`).toBe(true);
    skill = parseSkillMd(NANOCLAW_SKILL);
  });

  // ── BASIC VALIDITY ────────────────────────────────────────────────
  it('should exist and be readable', () => {
    // WHY 100 chars minimum: A SKILL.md shorter than 100 chars is
    // effectively empty — it wouldn't contain enough guidance for
    // an agent to use the CLI.
    expect(skill.body.length).toBeGreaterThan(100);
  });

  // ── CRITICAL CLI FLAGS ────────────────────────────────────────────
  // Same flags as OpenClaw — NanoClaw agents need them too.
  it('should document --json flag usage', () => {
    expect(skill.body).toContain('--json');
  });

  it('should document --yes flag for write operations', () => {
    expect(skill.body).toContain('--yes');
  });

  it('should document --latest-reply flag', () => {
    expect(skill.body).toContain('--latest-reply');
  });

  // ── COMMAND COVERAGE ──────────────────────────────────────────────
  // Same coverage check as OpenClaw — both skill files must document
  // ALL commands. See the OpenClaw version for full debugging guidance.
  it('should document all CLI commands', () => {
    const documented = extractDocumentedCommands(skill.body);
    const expected = getCliCommands();
    const missing = expected.filter(cmd => !documented.has(cmd));

    expect(missing, `Commands missing from NanoClaw SKILL.md: ${missing.join(', ')}`).toEqual([]);
  });

  // ── SECTION PRESENCE ──────────────────────────────────────────────
  it('should have an OneDrive section', () => {
    expect(skill.body).toMatch(/OneDrive|## Drive|drive list|drive upload/i);
  });

  it('should have calendar write commands', () => {
    expect(skill.body).toContain('calendar create');
    expect(skill.body).toContain('calendar delete');
  });

  // ── NANOCLAW-SPECIFIC SECTIONS ────────────────────────────────────
  // These sections exist only in the NanoClaw skill because they
  // relate to NanoClaw's container/group architecture.

  it('should have CLAUDE.md template', () => {
    // WHY: NanoClaw groups use CLAUDE.md for agent context. The skill
    // should provide a ready-to-paste template so users don't have to
    // write it from scratch.
    expect(skill.body).toMatch(/CLAUDE\.md/i);
  });

  it('should have container volume mount guidance', () => {
    // WHY: NanoClaw containers are ephemeral by default. The
    // ~/.outlook-cli/ directory must be volume-mounted for token
    // persistence — otherwise the user must re-authenticate every
    // time the container restarts.
    expect(skill.body).toMatch(/volume|mount|\.outlook-cli/i);
  });

  it('should have scheduled task patterns', () => {
    // WHY: NanoClaw's task scheduler is a key differentiator. The
    // skill should show how to set up cron-based inbox monitoring,
    // interval-based email checks, and one-time tasks.
    expect(skill.body).toMatch(/schedule|cron|task/i);
  });

  it('should have error handling section', () => {
    expect(skill.body).toMatch(/error|handling/i);
  });
});

// ═══════════════════════════════════════════════════════════════════════
// Skill File Structure Tests
// ═══════════════════════════════════════════════════════════════════════
// WHY: Verifies that ALL required files exist in the skill directories.
// Each file serves a specific purpose:
//   - SKILL.md: The LLM instruction manual
//   - setup.ps1/sh: One-time authentication and configuration
//   - gateway.ps1/sh: Real-time event channel (JSONL output)
//
// Missing files cause silent failures — the agent or gateway just
// doesn't work, with no error message explaining why.

describe('Skill file structure', () => {
  const skillFiles = [
    // OpenClaw skill — full cross-platform support
    ['skill/openclaw/SKILL.md', true],
    ['skill/openclaw/setup.ps1', true],
    ['skill/openclaw/setup.sh', true],
    ['skill/openclaw/gateway.ps1', true],
    ['skill/openclaw/gateway.sh', true],
    // NanoClaw skill — full cross-platform support
    ['skill/nanoclaw/SKILL.md', true],
    ['skill/nanoclaw/setup.ps1', true],
    ['skill/nanoclaw/setup.sh', true],
    ['skill/nanoclaw/gateway.ps1', true],
    ['skill/nanoclaw/gateway.sh', true],
  ];

  // WHY it.each: Generates one test per file, so failures pinpoint
  // exactly which file is missing instead of a generic "files missing" error.
  it.each(skillFiles)('should have %s', (relativePath, expected) => {
    const fullPath = join(ROOT, relativePath);
    expect(existsSync(fullPath), `Missing: ${relativePath}`).toBe(expected);
  });
});

// ═══════════════════════════════════════════════════════════════════════
// Gateway Script Validation Tests
// ═══════════════════════════════════════════════════════════════════════
// WHY: Gateway scripts are the real-time event channel between the CLI
// and the agent platform. These tests verify two critical properties:
//
// 1. --no-calendar is OPTIONAL, not hardcoded. Calendar events are
//    high-value signals (meeting invites, cancellations) and should be
//    included by default. A previous bug had --no-calendar hardcoded
//    in all gateway scripts, making agents blind to calendar changes.
//
// 2. Status output goes to STDERR, not stdout. The agent platform reads
//    JSONL events from stdout — any non-JSONL output (status messages,
//    errors) would corrupt the event stream.
//
// HOW TO DEBUG:
//   - "--no-calendar as optional" failure: Check the gateway script for
//     hardcoded --no-calendar in the watch command arguments. It should
//     only be added when the user explicitly passes the flag.
//   - "stderr" failure: Check that status messages use Write-Error or
//     >&2 redirection, not Write-Host or echo to stdout.

describe('Gateway script validation', () => {

  // ── OPENCLAW GATEWAY.PS1 ──────────────────────────────────────────
  it('should have --no-calendar as optional flag in OpenClaw gateway.ps1', () => {
    const content = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.ps1'), 'utf8');

    // Must have the parameter (for user opt-in)
    expect(content).toContain('NoCalendar');

    // Must NOT have --no-calendar hardcoded in the watch command args.
    // This regex detects the pattern where --no-calendar appears as a
    // fixed argument between --jsonl and --folder.
    expect(content).not.toMatch(/"\s*--no-calendar\s*",?\s*\n\s*"--folder"/);
  });

  // ── OPENCLAW GATEWAY.SH ──────────────────────────────────────────
  it('should have --no-calendar as optional flag in OpenClaw gateway.sh', () => {
    const content = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.sh'), 'utf8');

    // Must parse --no-calendar as a flag (user opt-in)
    expect(content).toContain('no-calendar');

    // Must NOT have --no-calendar hardcoded between other fixed args
    expect(content).not.toMatch(/--jsonl\s*\n\s*--no-calendar\s*\n\s*--folder/);
  });

  // ── NANOCLAW GATEWAY.SH ──────────────────────────────────────────
  it('should have --no-calendar as optional flag in NanoClaw gateway.sh', () => {
    const content = readFileSync(join(ROOT, 'skill', 'nanoclaw', 'gateway.sh'), 'utf8');
    expect(content).toContain('no-calendar');
    expect(content).not.toMatch(/--jsonl\s*\n\s*--no-calendar\s*\n\s*--folder/);
  });

  // ── NANOCLAW GATEWAY.PS1 ──────────────────────────────────────────
  it('should have --no-calendar as optional flag in NanoClaw gateway.ps1', () => {
    const content = readFileSync(join(ROOT, 'skill', 'nanoclaw', 'gateway.ps1'), 'utf8');
    expect(content).toContain('NoCalendar');
    expect(content).not.toMatch(/"\s*--no-calendar\s*",?\s*\n\s*"--folder"/);
  });

  // ── STDERR FOR STATUS: PowerShell ─────────────────────────────────
  // WHY: Gateway stdout is the JSONL event stream consumed by the agent
  // platform. Any non-JSONL text (status messages, errors) on stdout
  // would corrupt the stream and crash the agent.
  it('should output status to stderr in OpenClaw gateway.ps1', () => {
    const content = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.ps1'), 'utf8');
    // PowerShell uses [Console]::Error.WriteLine or Write-Error for stderr
    expect(content).toMatch(/Error\.WriteLine|stderr/i);
  });

  // ── STDERR FOR STATUS: Bash ───────────────────────────────────────
  it('should output status to stderr in gateway.sh scripts', () => {
    const openclawSh = readFileSync(join(ROOT, 'skill', 'openclaw', 'gateway.sh'), 'utf8');
    const nanoclawSh = readFileSync(join(ROOT, 'skill', 'nanoclaw', 'gateway.sh'), 'utf8');

    // Bash uses >&2 to redirect output to stderr
    expect(openclawSh).toContain('>&2');
    expect(nanoclawSh).toContain('>&2');
  });
});
