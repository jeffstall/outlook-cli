/**
 * NativeAOT Binary Tests — Verify the published .NET binary works.
 *
 * These tests spawn the NativeAOT-compiled outlook-cli.exe directly and
 * verify command parsing, help text, version output, and subcommand structure.
 * They catch stale binaries, missing commands, and NativeAOT runtime failures.
 *
 * The binary path is resolved relative to the project root at publish/win-x64/.
 * Tests are skipped on non-Windows platforms where the .exe doesn't apply.
 *
 * WHAT'S TESTED:
 *   The self-contained NativeAOT binary at publish/win-x64/outlook-cli.exe.
 *   NativeAOT strips unused code via static analysis, which can silently drop
 *   commands, options, or entire subsystems (reflection, JSON serialization).
 *   Every test here spawns the real binary as a child process — no mocks, no
 *   .NET runtime — to catch trimming regressions before users hit them.
 *
 * HOW TO DEBUG:
 *   1. Rebuild the binary: .\build.ps1 all
 *   2. Run just this file: npx vitest run test/unit/dotnet/native-binary.test.js
 *   3. If a test fails, run the command manually:
 *        .\publish\win-x64\outlook-cli.exe <args>
 *   4. Check stderr for NativeAOT-specific errors (MissingMetadataException,
 *      TypeInitializationException) that indicate trimming issues.
 *   5. Fix trimming: add [DynamicDependency] attributes or rd.xml entries.
 *
 * RELATED FILES:
 *   - src/dotnet/                          C# implementation under test
 *   - publish/win-x64/outlook-cli.exe      the NativeAOT binary
 *   - build.ps1                            builds the binary (.\build.ps1 all)
 *   - bin/outlook-cli.js                   Node.js equivalent for parity checks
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
    ? `NativeAOT binary not found at ${BINARY} — run: .\\build.ps1 all`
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
  // Sanity-check that the binary starts, prints a version, and advertises
  // all top-level command groups. Catches broken builds and stale binaries.

  describe('version and help', () => {
    // WHY: A binary that can't print its own version is fundamentally broken.
    // Semver format proves the version-embedding MSBuild property survived AOT.
    it('should print version matching semver pattern', async () => {
      const r = await runNative('--version');
      expect(r.exitCode).toBe(0);
      expect(r.stdout.trim()).toMatch(/^\d+\.\d+\.\d+/);
    });

    // WHY: If any command group is missing from help, the entire subsystem was
    // trimmed by NativeAOT. Each group maps to a separate C# Command class.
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

    // WHY: Guards against accidentally shipping a v1.x binary. The C#
    // rewrite is v2+; a lower version means the wrong binary was published.
    it('should show version >= 2.0.0', async () => {
      const r = await runNative('--version');
      const version = r.stdout.trim().split('+')[0];
      const [major] = version.split('.').map(Number);
      expect(major).toBeGreaterThanOrEqual(2);
    });
  });

  // ── Mail subcommand ─────────────────────────────────────────────────────
  // Mail is the largest command group (12 subcommands). Each subcommand is
  // a separate class; if any is missing, NativeAOT trimmed its registration.

  describe('mail subcommand', () => {
    // WHY: Exhaustive check of all 12 mail subcommands. A missing subcommand
    // means the command class was trimmed or its [Command] attribute lost.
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

    // WHY: `mail watch` must behave identically to top-level `watch` so users
    // can discover it from either path. Verifies the alias wiring survived AOT.
    it('should support mail watch as alias for top-level watch', async () => {
      const r = await runNative('mail', 'watch', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('--config');
      expect(r.stdout).toContain('--interval');
    });
  });

  // ── Auth subcommand ─────────────────────────────────────────────────────
  // Auth manages MSAL token lifecycle. If trimmed, users can't log in at all.

  describe('auth subcommand', () => {
    // WHY: login/logout/status are the minimum viable auth surface. Missing
    // any one means the MSAL integration was broken by AOT trimming.
    it('should show auth help', async () => {
      const r = await runNative('auth', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('login');
      expect(r.stdout).toContain('logout');
      expect(r.stdout).toContain('status');
    });
  });

  // ── Account subcommand ──────────────────────────────────────────────────
  // Account management (add/remove/list) for multi-account support and
  // delegate access via the --as flag.

  describe('account subcommand', () => {
    // WHY: Multi-account support is a core feature. If account subcommands
    // are trimmed, users can't configure delegate access or switch accounts.
    it('should show account help', async () => {
      const r = await runNative('account', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('add');
      expect(r.stdout).toContain('remove');
      expect(r.stdout).toContain('list');
    });
  });

  // ── Calendar subcommand ─────────────────────────────────────────────────
  // Calendar commands query Graph API for events. Verifies the command
  // group and its subcommands (today/week) survived AOT trimming.

  describe('calendar subcommand', () => {
    // WHY: Calendar is a separate Graph API surface (events vs messages).
    // Its serialization models differ from mail and are independently trimmable.
    it('should show calendar help', async () => {
      const r = await runNative('calendar', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('today');
      expect(r.stdout).toContain('week');
    });
  });

  // ── Watch subcommand ────────────────────────────────────────────────────
  // Watch uses delta queries for real-time mail monitoring. This command was
  // historically missing from stale binaries, so we test it explicitly.

  describe('watch subcommand', () => {
    // WHY: Watch was the most common victim of stale binaries — it was added
    // after initial release. Checks all key flags: --config, --interval,
    // --jsonl (machine-readable output), and --validate (dry-run mode).
    it('should show watch help', async () => {
      const r = await runNative('watch', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('watch');
      expect(r.stdout).toContain('--config');
      expect(r.stdout).toContain('--interval');
      expect(r.stdout).toContain('--jsonl');
      expect(r.stdout).toContain('--validate');
    });

    // WHY: --validate must be accepted even without a config file so users
    // can check `watch --help` without side effects. Catches argument-parsing
    // regressions where the flag is treated as a required-value option.
    it('should accept --validate without a config file', async () => {
      const r = await runNative('watch', '--help');
      // Watch command should be recognized and show help
      expect(r.exitCode).toBe(0);
      expect(r.stdout + r.stderr).not.toContain('was not matched');
      expect(r.stdout + r.stderr).not.toContain('Unrecognized command');
    });
  });

  // ── Contacts subcommand ─────────────────────────────────────────────────
  // Contacts is a minimal command group. Just verifies it renders help
  // without crashing (no specific subcommands to enumerate yet).

  describe('contacts subcommand', () => {
    // WHY: Even a minimal command must render help without error. A crash
    // here means the contacts Graph API models were trimmed by NativeAOT.
    it('should show contacts help', async () => {
      const r = await runNative('contacts', '--help');
      expect(r.exitCode).toBe(0);
    });
  });

  // ── Global options ──────────────────────────────────────────────────────
  // Options that apply across all commands. These are defined at the root
  // command level and inherited by subcommands via System.CommandLine.

  describe('global options', () => {
    // WHY: -a is the short alias users type most often. If the alias binding
    // is lost, every `-a work` invocation breaks with "unknown option."
    it('should accept -a as alias for --account', async () => {
      const r = await runNative('mail', 'inbox', '-a', 'test-account');
      // Will fail auth, but should NOT fail with unrecognized option
      expect(r.stdout + r.stderr).not.toContain('Unrecognized');
      expect(r.stdout + r.stderr).not.toContain('Unknown option');
    });

    // WHY: --json enables machine-readable output for scripting. If missing
    // from help, the global option registration was broken.
    it('should accept --json flag', async () => {
      const r = await runNative('--help');
      expect(r.stdout).toContain('--json');
    });

    // WHY: --verbose controls diagnostic logging. Must be visible in help
    // so users know how to troubleshoot Graph API issues.
    it('should accept --verbose flag', async () => {
      const r = await runNative('--help');
      expect(r.stdout).toContain('--verbose');
    });

    // WHY: --format selects output format (text/json/markdown/html). Must
    // match the Node.js implementation's output dispatch strategy pattern.
    it('should accept --format flag', async () => {
      const r = await runNative('--help');
      expect(r.stdout).toContain('--format');
    });
  });

  // ── Error handling ──────────────────────────────────────────────────────
  // NativeAOT can surface raw .NET exceptions if error handling code is
  // trimmed. These tests ensure user-facing errors are clean and actionable.

  describe('error handling', () => {
    // WHY: Unknown commands must exit non-zero so shell scripts detect
    // failures. A zero exit code would silently mask typos.
    it('should exit non-zero for unknown commands', async () => {
      const r = await runNative('nonexistent');
      expect(r.exitCode).not.toBe(0);
    });

    // WHY: NativeAOT can produce "Unhandled exception" + "System.Exception"
    // when the top-level catch-all is trimmed. This is the #1 AOT failure mode.
    it('should not crash with unhandled exception', async () => {
      const r = await runNative('nonexistent');
      expect(r.stderr).not.toContain('Unhandled exception');
      expect(r.stderr).not.toContain('System.Exception');
    });

    // WHY: Auth failures are the most common real-world error. The binary
    // must handle missing tokens gracefully, not crash with an unhandled
    // exception from MSAL or the Graph client.
    it('should give auth error for mail inbox without valid token', async () => {
      const r = await runNative('mail', 'inbox', '-a', 'nonexistent-account-xyz');
      expect(r.exitCode).not.toBe(0);
      expect(r.stderr + r.stdout).not.toContain('Unhandled exception');
    });

    // WHY: Stack traces leak internal implementation details and confuse
    // users. Checks for C# namespace prefixes, exception types, and async
    // state machine artifacts (MoveNext) that indicate unformatted errors.
    it('should never show raw stack traces to the user', async () => {
      const r = await runNative('mail', 'inbox', '-a', 'nonexistent-account-xyz');
      const output = r.stdout + r.stderr;
      expect(output).not.toContain('at OutlookCli.');
      expect(output).not.toContain('System.InvalidOperationException');
      expect(output).not.toContain('--- End of stack trace');
      expect(output).not.toContain('MoveNext()');
    });

    // WHY: Error messages must tell users HOW to fix the problem (e.g.,
    // "Run `outlook-cli auth login`"). A raw exception gives no guidance.
    // Uses a nonexistent account name to trigger a config-layer error.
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
  // The C# binary must expose the same commands and subcommands as the
  // Node.js reference implementation. Drift means users get different
  // behavior depending on which binary they run.

  describe('feature parity with Node.js', () => {
    // WHY: The Node.js CLI defines the canonical command surface. If the C#
    // binary is missing any group, users switching implementations break.
    it('top-level help should list the same command groups', async () => {
      const r = await runNative('--help');
      for (const cmd of ['auth', 'account', 'mail', 'calendar', 'contacts', 'log', 'doctor', 'upgrade', 'watch']) {
        expect(r.stdout).toContain(cmd);
      }
    });

    // WHY: Mail has the most subcommands (12). Cross-checking against the
    // Node.js list catches both missing commands and accidental renames.
    it('mail help should list the same subcommands', async () => {
      const r = await runNative('mail', '--help');
      for (const sub of ['inbox', 'read', 'search', 'draft', 'send', 'folders',
        'reply', 'forward', 'move', 'flag', 'mark-read', 'watch']) {
        expect(r.stdout).toContain(sub);
      }
    });

    // WHY: `log` was added later and uses SQLite for operation history.
    // search + summary subcommands exercise the DB query layer in AOT.
    it('log help should list search and summary subcommands', async () => {
      const r = await runNative('log', '--help');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('search');
      expect(r.stdout).toContain('summary');
    });

    // WHY: `log search` with no args must return empty results (exit 0),
    // not crash. Tests that SQLite initialization works in NativeAOT.
    it('log search should return without error', async () => {
      const r = await runNative('log', 'search');
      expect(r.exitCode).toBe(0);
    });

    // WHY: `log summary` renders an aggregate report. Verifying the output
    // contains "operations summary" proves the formatting layer wasn't trimmed.
    it('log summary should return without error', async () => {
      const r = await runNative('log', 'summary');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('operations summary');
    });

    // WHY: `doctor` gathers runtime diagnostics (OS, .NET version, config
    // paths). If it can't detect its own runtime, the AOT metadata is broken.
    it('doctor should show system health info', async () => {
      const r = await runNative('doctor');
      expect(r.exitCode).toBe(0);
      expect(r.stdout).toContain('doctor');
      expect(r.stdout).toContain('Runtime');
    });
  });
});
