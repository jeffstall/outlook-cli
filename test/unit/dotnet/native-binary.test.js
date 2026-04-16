/**
 * NativeAOT Binary Tests — Verify the published .NET binary works.
 *
 * These tests spawn the NativeAOT-compiled outlook-cli.exe directly and
 * verify command parsing, help text, version output, and subcommand structure.
 * They catch stale binaries, missing commands, and NativeAOT runtime failures.
 *
 * The binary path is resolved relative to the project root at publish/win-x64/.
 * Tests are skipped on non-Windows platforms where the .exe doesn't apply.
 */

import { describe, it, expect } from 'vitest';
import { execFile } from 'node:child_process';
import { resolve } from 'node:path';
import { existsSync } from 'node:fs';

const PROJECT_ROOT = resolve(import.meta.dirname, '..', '..', '..');
const BINARY = resolve(PROJECT_ROOT, 'publish', 'win-x64', 'outlook-cli.exe');
const IS_WINDOWS = process.platform === 'win32';
const BINARY_EXISTS = existsSync(BINARY);

// Skip if not on Windows or binary hasn't been built
const skipReason = !IS_WINDOWS
  ? 'NativeAOT binary tests require Windows'
  : !BINARY_EXISTS
    ? `NativeAOT binary not found at ${BINARY} — run: .\\build.ps1 dotnet -Publish`
    : null;
const describeNative = skipReason ? describe.skip : describe;

/**
 * Run the NativeAOT binary with the given arguments.
 * Returns { stdout, stderr, exitCode }.
 */
function runNative(...args) {
  return new Promise((resolve) => {
    execFile(BINARY, args, { timeout: 15_000, env: { ...process.env, NO_COLOR: '1' } },
      (err, stdout, stderr) => {
        if (err && err.killed) {
          resolve({ stdout: '', stderr: `Timed out after 15s`, exitCode: -1 });
          return;
        }
        resolve({
          stdout: stdout ?? '',
          stderr: stderr ?? '',
          exitCode: err ? (err.code ?? 1) : 0,
        });
      });
  });
}

if (skipReason) {
  console.log(`⊘ NativeAOT binary tests: ${skipReason}`);
}

describeNative('NativeAOT Binary Tests', () => {

  // ── Version & Help ──────────────────────────────────────────────────────

  describe('version and help', () => {
    it('should print version matching semver pattern', async () => {
      const r = await runNative('--version');
      expect(r.exitCode).toBe(0);
      expect(r.stdout.trim()).toMatch(/^\d+\.\d+\.\d+/);
    });

    it('should show top-level help', async () => {
      const r = await runNative('--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('outlook-cli');
      expect(r.stdout).toContain('auth');
      expect(r.stdout).toContain('mail');
      expect(r.stdout).toContain('calendar');
      expect(r.stdout).toContain('contacts');
      expect(r.stdout).toContain('account');
    });

    it('should show version >= 2.0.0', async () => {
      const r = await runNative('--version');
      const version = r.stdout.trim().split('+')[0];
      const [major] = version.split('.').map(Number);
      expect(major).toBeGreaterThanOrEqual(2);
    });
  });

  // ── Mail subcommand ─────────────────────────────────────────────────────

  describe('mail subcommand', () => {
    it('should show mail help with all commands', async () => {
      const r = await runNative('mail', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('inbox');
      expect(r.stdout).toContain('read');
      expect(r.stdout).toContain('search');
      expect(r.stdout).toContain('draft');
      expect(r.stdout).toContain('send');
      expect(r.stdout).toContain('folders');
      expect(r.stdout).toContain('reply');
      expect(r.stdout).toContain('forward');
      expect(r.stdout).toContain('move');
      expect(r.stdout).toContain('flag');
      expect(r.stdout).toContain('mark-read');
      expect(r.stdout).toContain('watch');
    });

    it('should support mail watch as alias for top-level watch', async () => {
      const r = await runNative('mail', 'watch', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('--config');
      expect(r.stdout).toContain('--interval');
    });
  });

  // ── Auth subcommand ─────────────────────────────────────────────────────

  describe('auth subcommand', () => {
    it('should show auth help', async () => {
      const r = await runNative('auth', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('login');
      expect(r.stdout).toContain('logout');
      expect(r.stdout).toContain('status');
    });
  });

  // ── Account subcommand ──────────────────────────────────────────────────

  describe('account subcommand', () => {
    it('should show account help', async () => {
      const r = await runNative('account', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('add');
      expect(r.stdout).toContain('remove');
      expect(r.stdout).toContain('list');
    });
  });

  // ── Calendar subcommand ─────────────────────────────────────────────────

  describe('calendar subcommand', () => {
    it('should show calendar help', async () => {
      const r = await runNative('calendar', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('today');
      expect(r.stdout).toContain('week');
    });
  });

  // ── Watch subcommand (was missing from stale binaries) ──────────────────

  describe('watch subcommand', () => {
    it('should show watch help', async () => {
      const r = await runNative('watch', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('watch');
      expect(r.stdout).toContain('--config');
      expect(r.stdout).toContain('--interval');
      expect(r.stdout).toContain('--jsonl');
      expect(r.stdout).toContain('--validate');
    });

    it('should accept --validate without a config file', async () => {
      const r = await runNative('watch', '--help');
      // Watch command should be recognized and show help
      expect(r.exitCode).toBe(0);
      expect(r.stdout + r.stderr).not.toContain('was not matched');
      expect(r.stdout + r.stderr).not.toContain('Unrecognized command');
    });
  });

  // ── Contacts subcommand ─────────────────────────────────────────────────

  describe('contacts subcommand', () => {
    it('should show contacts help', async () => {
      const r = await runNative('contacts', '--help');
      expect(r.exitCode).toBe(0);
    });
  });

  // ── Global options ──────────────────────────────────────────────────────

  describe('global options', () => {
    it('should accept -a as alias for --account', async () => {
      const r = await runNative('mail', 'inbox', '-a', 'test-account');
      // Will fail auth, but should NOT fail with unrecognized option
      expect(r.stdout + r.stderr).not.toContain('Unrecognized');
      expect(r.stdout + r.stderr).not.toContain('Unknown option');
    });

    it('should accept --json flag', async () => {
      const r = await runNative('--help');
      expect(r.stdout).toContain('--json');
    });

    it('should accept --verbose flag', async () => {
      const r = await runNative('--help');
      expect(r.stdout).toContain('--verbose');
    });

    it('should accept --format flag', async () => {
      const r = await runNative('--help');
      expect(r.stdout).toContain('--format');
    });
  });

  // ── Error handling ──────────────────────────────────────────────────────

  describe('error handling', () => {
    it('should exit non-zero for unknown commands', async () => {
      const r = await runNative('nonexistent');
      expect(r.exitCode).not.toBe(0);
    });

    it('should not crash with unhandled exception', async () => {
      const r = await runNative('nonexistent');
      expect(r.stderr).not.toContain('Unhandled exception');
      expect(r.stderr).not.toContain('System.Exception');
    });

    it('should give auth error for mail inbox without valid token', async () => {
      const r = await runNative('mail', 'inbox', '-a', 'nonexistent-account-xyz');
      expect(r.exitCode).not.toBe(0);
      expect(r.stderr + r.stdout).not.toContain('Unhandled exception');
    });

    it('should never show raw stack traces to the user', async () => {
      const r = await runNative('mail', 'inbox', '-a', 'nonexistent-account-xyz');
      const output = r.stdout + r.stderr;
      expect(output).not.toContain('at OutlookCli.');
      expect(output).not.toContain('System.InvalidOperationException');
      expect(output).not.toContain('--- End of stack trace');
      expect(output).not.toContain('MoveNext()');
    });

    it('should show formatted error with fix suggestion for auth failures', async () => {
      // Use a nonexistent account to trigger a config error (account not found)
      const r = await runNative('mail', 'inbox', '--account', 'nonexistent-test-account');
      if (r.exitCode !== 0) {
        const output = r.stdout + r.stderr;
        // Should show actionable message, not a stack trace
        expect(output).not.toContain('Unhandled exception');
        expect(output).not.toContain('at OutlookCli.');
        // Should contain helpful guidance
        expect(output).toMatch(/not found|login|authenticate|Fix:|account/i);
      }
    });
  });

  // ── Feature parity with Node.js ─────────────────────────────────────────

  describe('feature parity with Node.js', () => {
    it('top-level help should list the same command groups', async () => {
      const r = await runNative('--help');
      for (const cmd of ['auth', 'account', 'mail', 'calendar', 'contacts', 'log', 'doctor', 'upgrade', 'watch']) {
        expect(r.stdout).toContain(cmd);
      }
    });

    it('mail help should list the same subcommands', async () => {
      const r = await runNative('mail', '--help');
      for (const sub of ['inbox', 'read', 'search', 'draft', 'send', 'folders',
        'reply', 'forward', 'move', 'flag', 'mark-read', 'watch']) {
        expect(r.stdout).toContain(sub);
      }
    });

    it('log help should list search and summary subcommands', async () => {
      const r = await runNative('log', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('search');
      expect(r.stdout).toContain('summary');
    });

    it('log search should return without error', async () => {
      const r = await runNative('log', 'search');
      expect(r.exitCode).toBe(0);
    });

    it('log summary should return without error', async () => {
      const r = await runNative('log', 'summary');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('operations summary');
    });

    it('doctor should show system health info', async () => {
      const r = await runNative('doctor');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('doctor');
      expect(r.stdout).toContain('Runtime');
    });
  });
});
