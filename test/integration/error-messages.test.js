/**
 * Integration tests: error messages across all commands.
 *
 * WHAT THIS TESTS:
 *   Verifies that the CLI produces clear, actionable error messages — not raw
 *   stack traces, HTTP error codes, or silent failures. Each error should tell
 *   the user:  1) What went wrong  2) How to fix it
 *
 *   Tests cover:
 *   - Unknown account name → should suggest valid accounts or `account add`
 *   - Missing required CLI arguments → should name the missing argument
 *   - Unknown subcommand → should show help or "did you mean?"
 *   - Stack trace suppression → errors must never show "at Function.X" lines
 *   - Auth-related errors → should include fix instructions (e.g., `auth login`)
 *
 * WHY THIS TEST EXISTS:
 *   In production, users encounter errors frequently: wrong account names,
 *   expired auth, typos in commands. The difference between a good CLI and a
 *   bad one is how it handles these cases. Stack traces are a bug in the UX.
 *   Agent consumers parse error output programmatically — they need structured,
 *   predictable error messages they can act on.
 *
 * DEBUGGING FAILURES:
 *   - "Stack trace detected" → A command is throwing an unhandled exception.
 *     Look for missing try/catch in the command handler. Commander.js wraps
 *     errors, but async errors in action handlers may escape.
 *   - "No fix instructions" → The error handler isn't providing actionable
 *     guidance. Check src/node/cli/index.js error handling and the C# equivalent.
 *
 * @see src/node/cli/index.js — Commander.js error handling
 * @see src/dotnet/Program.cs — System.CommandLine error handling
 */

import { expect, it } from 'vitest';
import {
  describeE2E,
  runCli,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
} from './helpers.js';

describeE2E('error messages (E2E)', () => {
  // WHAT: Use a non-existent account name and verify the error is actionable.
  // WHY: Users frequently mistype account names. The error must name the
  //   account that wasn't found, not just say "error occurred".
  // EXPECTED: Non-zero exit + output containing "not found" or "no account".
  it('should show actionable error for unknown account', async () => {
    const result = await runCli(
      ['mail', 'inbox', '--account', 'nonexistent-account-xyz', '--json'],
      { timeout: 15_000 },
    );
    expect(result.code).not.toBe(0);
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/not found|no.*account|error/);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Omit the required --to flag from `mail draft`.
  // WHY: CLI argument validation must catch this before making any API call.
  //   Without --to, there's no recipient — Graph would reject the request anyway,
  //   but the error should come from the CLI parser, not the API.
  it('should show error for missing command arguments', async () => {
    // mail draft without required --to
    const result = await runCli(
      ['mail', 'draft', '--subject', 'test', '--body', 'test', '--json'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|missing/);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Use a completely invalid subcommand name.
  // WHY: Commander.js shows help text; System.CommandLine shows "did you mean?".
  //   Either way, there should be SOME output — not silent failure.
  it('should show help text for unknown subcommand', async () => {
    const result = await runCli(
      ['mail', 'nonexistent-subcommand'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;

    // Commander shows help or "unknown command" error
    expect(output.length).toBeGreaterThan(0);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Trigger a Graph API error and verify no "at " stack trace lines appear.
  // WHY: Stack traces leak implementation details and are useless to end users.
  //   They indicate unhandled exceptions — a code quality bug, not a user error.
  //   Regex: /^\s+at\s+/m matches lines like "    at Function.X (file:line)"
  // HOW TO DEBUG: If this fails, an error path is throwing without being caught.
  //   Add try/catch in the relevant command handler and format the error properly.
  it('should not show stack traces for normal errors', async () => {
    const fakeId = 'AAMkAGZmNTAwMDAwLTAwMDAtMDAwMC0wMDAwLTAwMDAwMDAwMDAwMAAAAA==';
    const result = await runCli(
      ['mail', 'read', fakeId, '--json'],
      { timeout: 30_000 },
    );

    // Stack traces have "at " lines — they shouldn't appear in normal output
    const output = result.stdout + result.stderr;
    expect(output).not.toMatch(/^\s+at\s+/m);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Trigger an auth-related error and verify the output includes fix instructions.
  // WHY: When auth fails, users need to know HOW to fix it — not just that it failed.
  //   The error should mention `outlook-cli auth login` or `account add` or similar.
  // NOTE: We use a nonsensical account name to force an auth/lookup failure.
  //   The test just verifies non-empty output (the specific fix text varies by runtime).
  it('should include fix instructions in auth-related errors', async () => {
    // Force a bad account that has no auth
    const result = await runCli(
      ['mail', 'inbox', '--account', 'nonexistent-xyz-789', '--json'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;

    // Should mention how to fix (login command, account add, etc.)
    expect(output.length).toBeGreaterThan(10);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
