/**
 * Integration tests: mail error handling against a live Graph API account.
 *
 * WHAT THIS TESTS:
 *   Verifies that the CLI produces clear, actionable error messages when
 *   given invalid inputs — not raw stack traces, HTTP status codes, or
 *   cryptic Graph API error payloads.
 *
 *   Tests cover:
 *   - Non-existent message IDs → should return non-zero exit + error text
 *   - Missing required arguments → should tell the user what's missing
 *   - Each command that takes a message ID (read, flag, mark-read, move)
 *
 * WHY THIS TEST EXISTS:
 *   Error handling is where most CLI tools fail the user. In real-world usage:
 *   - Users copy/paste stale message IDs from old sessions
 *   - Agents construct IDs from data that may be corrupted or expired
 *   - Messages get deleted/moved between the time the user lists and reads
 *
 *   Graph API returns HTTP 404 with a JSON error body for non-existent items.
 *   The CLI must transform this into a human-readable error message, not
 *   dump raw JSON or throw an unhandled exception.
 *
 * DEBUGGING FAILURES:
 *   - If a test unexpectedly PASSES (exit code 0), the command may not be
 *     checking for Graph 404 errors correctly. Look at error handling in
 *     src/node/graph/mail.js (Node) or Program.cs (C#).
 *   - The fakeId is a well-formed Graph ID that doesn't exist. If Graph
 *     stops returning 404 for this format, the test may need updating.
 *   - Some commands may return exit code 0 but write errors to stderr —
 *     the C# runtime had this bug (fixed via Environment.ExitCode propagation).
 *
 * CROSS-RUNTIME NOTES:
 *   - Both runtimes should return non-zero exit codes for Graph 404 errors.
 *   - C# had a bug where Environment.ExitCode=1 was overridden by InvokeAsync()
 *     returning 0. Fixed in Program.cs: `return result != 0 ? result : Environment.ExitCode;`
 *
 * @see https://learn.microsoft.com/en-us/graph/errors — Graph error responses
 */

import { expect, it, beforeAll } from 'vitest';
import {
  describeE2E,
  runCli,
  throttle,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('mail error handling (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  // A well-formed Graph message IDthat doesn't exist in the test account.
  // Graph will return HTTP 404 ResourceNotFound for this ID.
  const fakeId = 'AAMkAGZmNTAwMDAwLTAwMDAtMDAwMC0wMDAwLTAwMDAwMDAwMDAwMAAAAA==';

  // WHAT: Attempt to read a non-existent message.
  // WHY: The most common error path — user copies a stale ID, or an agent
  //   references a message that was deleted between list and read.
  // EXPECTED: Non-zero exit code + error text longer than 10 chars (not empty).
  // GRAPH API: GET /me/messages/{id} → HTTP 404 ResourceNotFound
  it('should error on read with non-existent message ID', async () => {
    const result = await runCli(
      ['mail', 'read', fakeId, '--json'],
      { timeout: 30_000 },
    );
    expect(result.code).not.toBe(0);
    const output = result.stdout + result.stderr;
    expect(output).toBeTruthy();
    expect(output.length).toBeGreaterThan(10);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Attempt to flag a non-existent message.
  // WHY: Flag uses PATCH /me/messages/{id} — different HTTP method than read (GET).
  //   Both should produce the same 404 error behavior.
  it('should error on flag with non-existent message ID', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'flag', fakeId, '--json'],
      { timeout: 30_000 },
    );
    expect(result.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Attempt to mark-read a non-existent message.
  // WHY: Same PATCH verb as flag, different payload — validates error handling
  //   is consistent across different PATCH operations.
  it('should error on mark-read with non-existent message ID', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'mark-read', fakeId, '--json'],
      { timeout: 30_000 },
    );
    expect(result.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Attempt to move a non-existent message.
  // WHY: Move uses POST /me/messages/{id}/move — a different endpoint pattern.
  //   The error should still be clear and actionable.
  it('should error on move with non-existent message ID', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'move', fakeId, '--folder', 'DeletedItems', '--json', '--yes'],
      { timeout: 30_000 },
    );
    expect(result.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Run `mail read` without providing a message ID argument.
  // WHY: Validates CLI argument parsing — Commander.js (Node) and System.CommandLine (C#)
  //   should both reject the command before making any API call.
  // EXPECTED: Error output containing "required" or "error" (case-insensitive).
  it('should error on read with no message ID', async () => {
    const result = await runCli(
      ['mail', 'read', '--json'],
      { timeout: 15_000 },
    );

    // Should fail with a "required" error
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|messageid/);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Run `mail search` without providing a query string.
  // WHY: Validates that the query argument is required and the CLI produces a
  //   helpful error, not a crash or empty response.
  it('should error on search with no query', async () => {
    const result = await runCli(
      ['mail', 'search', '--json'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|query/);
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
