/**
 * CLI Integration Tests — Cross-Implementation Test Suite
 *
 * PURPOSE:
 *   These tests exercise the CLI binary directly by spawning child processes. They verify the
 *   external interface (stdin/stdout/stderr/exit codes) without depending on implementation
 *   internals. Because both Node.js and C# produce the same CLI interface, these tests can
 *   run against EITHER implementation.
 *
 * HOW TO RUN:
 *   Node.js:  OUTLOOK_CLI_BIN="node bin/outlook-cli.js" npx vitest run test/cli-integration/
 *   C#:       OUTLOOK_CLI_BIN="dotnet run --project csharp/OutlookCli" npx vitest run test/cli-integration/
 *   Default:  npx vitest run test/cli-integration/  (uses Node.js)
 *
 * WHAT THESE TESTS VERIFY:
 *   - Command parsing: correct subcommands, options, help text
 *   - Output format: JSON output is valid JSON, text is human-readable
 *   - Exit codes: 0 for success, non-zero for errors
 *   - Error messages: user-friendly error text for common mistakes
 *   - Flag handling: --json, --format, --verbose, --account, etc.
 *
 * WHAT THESE TESTS DO NOT VERIFY:
 *   - Graph API interactions (those require authentication)
 *   - Encryption/crypto internals (covered by unit tests)
 *   - MSAL token flows (covered by unit tests)
 *
 * DESIGN DECISIONS:
 *   - Uses child_process.execFile for clean process isolation
 *   - Default timeout of 10s per test (CLI should respond quickly)
 *   - Tests are idempotent — no side effects on ~/.outlook-cli/
 */

import { describe, it, expect } from 'vitest';
import { execFile } from 'child_process';
import { promisify } from 'util';

const exec = promisify(execFile);

/**
 * Resolve the CLI binary command.
 *
 * Environment variable OUTLOOK_CLI_BIN overrides the default. This is how we switch between
 * Node.js and C# implementations.
 */
function getCliCommand() {
  const bin = process.env.OUTLOOK_CLI_BIN || 'node';
  const args = process.env.OUTLOOK_CLI_BIN
    ? []
    : [process.cwd() + '/bin/outlook-cli.js'];
  return { bin, baseArgs: args };
}

/**
 * Run a CLI command and capture output.
 */
async function runCli(...args) {
  const { bin, baseArgs } = getCliCommand();
  const allArgs = [...baseArgs, ...args];

  try {
    const { stdout, stderr } = await exec(bin, allArgs, {
      timeout: 10_000,
      env: { ...process.env, NO_COLOR: '1' }, // Disable color codes
    });
    return { stdout, stderr, exitCode: 0 };
  } catch (err) {
    return {
      stdout: err.stdout || '',
      stderr: err.stderr || '',
      exitCode: err.code || 1,
    };
  }
}

// ── Tests ───────────────────────────────────────────────────────────────

describe('CLI Integration Tests', () => {

  describe('Help and version', () => {
    // WHY: Verifies all top-level subcommands appear in --help output, catching forgotten
    // .addCommand() calls in Commander.js program setup.
    // IF THIS FAILS: a subcommand was not registered in src/node/cli/index.js.
    it('should show help text with --help', async () => {
      const result = await runCli('--help');
      expect(result.exitCode).toBe(0);
      expect(result.stdout).toContain('outlook-cli');
      expect(result.stdout).toContain('mail');
      expect(result.stdout).toContain('auth');
      expect(result.stdout).toContain('account');
    });

    // WHY: Ensures --version emits a valid semver string from package.json.
    // IF THIS FAILS: package.json "version" field is missing or malformed.
    it('should show version with --version', async () => {
      const result = await runCli('--version');
      expect(result.exitCode).toBe(0);
      expect(result.stdout.trim()).toMatch(/^\d+\.\d+\.\d+/);
    });
  });

  describe('Mail subcommand help', () => {
    // WHY: Catches missing mail sub-subcommands (inbox, read, search, draft). These are the
    // most-used commands — a broken registration here is critical.
    // IF THIS FAILS: a mail subcommand was not added in src/node/cli/mail.js.
    it('should show mail help', async () => {
      const result = await runCli('mail', '--help');
      expect(result.exitCode).toBe(0);
      expect(result.stdout).toContain('inbox');
      expect(result.stdout).toContain('read');
      expect(result.stdout).toContain('search');
      expect(result.stdout).toContain('draft');
    });
  });

  describe('Auth subcommand help', () => {
    // WHY: Auth subcommands (login/logout/status) are the entry point for all authenticated
    // operations — if these aren't registered, nothing works.
    // IF THIS FAILS: an auth subcommand was not added in src/node/cli/auth.js.
    it('should show auth help', async () => {
      const result = await runCli('auth', '--help');
      expect(result.exitCode).toBe(0);
      expect(result.stdout).toContain('login');
      expect(result.stdout).toContain('logout');
      expect(result.stdout).toContain('status');
    });
  });

  describe('Account subcommand help', () => {
    // WHY: Account management (add/remove/list) controls multi-account config. Missing
    // subcommands here silently break account setup workflows.
    // IF THIS FAILS: check src/node/cli/account.js subcommand registration.
    it('should show account help', async () => {
      const result = await runCli('account', '--help');
      expect(result.exitCode).toBe(0);
      expect(result.stdout).toContain('add');
      expect(result.stdout).toContain('remove');
      expect(result.stdout).toContain('list');
    });
  });

  describe('Calendar subcommand help', () => {
    // WHY: Calendar today/week are the primary calendar views — ensures they're registered and
    // visible in help output.
    // IF THIS FAILS: check src/node/cli/calendar.js subcommand registration.
    it('should show calendar help', async () => {
      const result = await runCli('calendar', '--help');
      expect(result.exitCode).toBe(0);
      expect(result.stdout).toContain('today');
      expect(result.stdout).toContain('week');
    });
  });

  describe('Watch subcommand help', () => {
    // WHY: Watch uses --interval and --jsonl flags (not subcommands), so this tests option
    // registration rather than subcommand registration.
    // IF THIS FAILS: check option definitions in src/node/cli/watch.js.
    it('should show watch help', async () => {
      const result = await runCli('watch', '--help');
      expect(result.exitCode).toBe(0);
      expect(result.stdout).toMatch(/watch|delta/i);
      expect(result.stdout).toContain('--interval');
      expect(result.stdout).toContain('--jsonl');
    });
  });

  describe('Unknown commands', () => {
    // WHY: Commander.js must reject unknown subcommands with non-zero exit. Without this,
    // typos like "outlook-cli mial" silently succeed with no output.
    // IF THIS FAILS: Commander.js error handling was overridden or disabled.
    it('should exit with error for unknown command', async () => {
      const result = await runCli('nonexistent');
      expect(result.exitCode).not.toBe(0);
    });
  });

  describe('Account list (no accounts configured)', () => {
    // WHY: This is the only test that runs a "real" command (not --help). It guards against
    // UnhandledPromiseRejection — the most common crash mode when ~/.outlook-cli/ config files
    // are missing or unreadable.
    // IF THIS FAILS: an async error path lacks try/catch in account list flow.
    it('should handle missing accounts gracefully', async () => {
      // This test assumes no accounts are configured in the test environment. In CI, we'd use
      // a temp HOME directory. For now, just verify it doesn't crash.
      const result = await runCli('account', 'list', '--json');

      // May exit 0 (empty list) or non-zero (no config) — both are acceptable — what matters
      // is it doesn't crash with an unhandled exception
      expect(result.stdout + result.stderr).not.toContain('UnhandledPromiseRejection');
    });
  });
});
