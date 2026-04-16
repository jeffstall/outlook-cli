/**
 * Integration tests: read-only account permissions.
 *
 * WHAT THIS TESTS:
 *   The per-account read-only mode that restricts write operations:
 *   - Adding an account with --read-only flag
 *   - Verifying account list shows [read-only] tag
 *   - Verifying write commands are blocked with clear error messages
 *   - Changing account mode with `account set`
 *   - Removing the test account when done (cleanup)
 *
 * WHY THIS TEST EXISTS:
 *   Read-only accounts are a safety mechanism for agent and monitoring scenarios.
 *   If an agent only needs to read email, it should not be able to accidentally
 *   send, delete, or modify anything. The write guard must:
 *   1. Block ALL write operations (mail send/draft/reply/forward/move/flag/
 *      mark-read/delete, calendar create/delete)
 *   2. Produce a clear, actionable error message
 *   3. Exit with non-zero code so agents detect the failure
 *
 * CROSS-RUNTIME NOTES:
 *   - Both Node.js and C# must block writes identically
 *   - Error message format: "Account \"<alias>\" is read-only" (both runtimes)
 *   - The write guard runs BEFORE any Graph API call, so these tests work
 *     even without network access or valid auth tokens
 *
 * DEBUGGING FAILURES:
 *   - If account add fails → accounts.json may be locked or unwritable
 *   - If write guard doesn't trigger → check that the mode was saved correctly
 *     in accounts.json. Run: outlook-cli account list --json
 *   - If cleanup fails → manually remove the test account:
 *     outlook-cli account remove readonly-test-tmp
 *
 * @see src/node/security/write-guard.js — Node.js write guard
 * @see src/dotnet/Program.cs — C# AssertWriteAllowed helper
 * @see src/node/accounts/manager.js — isReadOnly() method
 */

import { expect, it, afterAll } from 'vitest';
import {
  describeE2E,
  runCli,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
} from './helpers.js';

const TEST_ALIAS = 'readonly-test-tmp';

describeE2E('read-only account permissions (E2E)', () => {

  // Cleanup: remove the temporary test account after all tests
  afterAll(async () => {
    await runCli(['account', 'remove', TEST_ALIAS], { timeout: 10_000 });
  }, 15_000);

  // ── account add --read-only ─────────────────────────────────────────────

  // WHAT: Add a temporary account with --read-only mode.
  // WHY: This is the primary way users create restricted accounts.
  //   The account is created without auth (email placeholder). We only need
  //   the account entry in accounts.json to test the write guard.
  // EXPECTED: Exit 0, success message includes "read-only"
  it('should add a read-only account', async () => {
    const result = await runCli(
      ['account', 'add', TEST_ALIAS, '--client-id', 'fake-client-id', '--read-only'],
      { timeout: 10_000 },
    );
    expect(result.code).toBe(0);
    // Both runtimes should mention the alias in output
    expect(result.stdout).toContain(TEST_ALIAS);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify account list shows the [read-only] tag.
  // WHY: Users need to see at a glance which accounts are restricted.
  //   The JSON output should have mode: "read-only" for the test account.
  it('should show read-only tag in account list', async () => {
    const result = await runCli(
      ['account', 'list', '--json'],
      { timeout: 10_000 },
    );
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    const testAcct = parsed.accounts.find(a => a.alias === TEST_ALIAS);
    expect(testAcct).toBeDefined();
    expect(testAcct.mode).toBe('read-only');
  }, E2E_TEST_TIMEOUT);

  // ── write guard: mail commands ──────────────────────────────────────────

  // WHAT: Verify that mail draft is blocked for read-only accounts.
  // WHY: draft creates a new message — this is a write operation.
  // EXPECTED: Non-zero exit, stderr contains "read-only"
  // NOTE: The write guard runs before auth/Graph, so this works without a token.
  it('should block mail draft for read-only account', async () => {
    const result = await runCli(
      ['mail', 'draft', '--to', 'test@example.com', '--subject', 'test', '--account', TEST_ALIAS],
      { timeout: 10_000 },
    );
    expect(result.code).not.toBe(0);
    expect(result.stderr).toMatch(/read.only/i);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify that mail send is blocked for read-only accounts.
  // WHY: send dispatches a draft — this is a write operation.
  it('should block mail send for read-only account', async () => {
    const result = await runCli(
      ['mail', 'send', 'fake-msg-id', '--account', TEST_ALIAS],
      { timeout: 10_000 },
    );
    expect(result.code).not.toBe(0);
    expect(result.stderr).toMatch(/read.only/i);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify that mail delete is blocked for read-only accounts.
  it('should block mail delete for read-only account', async () => {
    const result = await runCli(
      ['mail', 'delete', 'fake-msg-id', '--account', TEST_ALIAS],
      { timeout: 10_000 },
    );
    expect(result.code).not.toBe(0);
    expect(result.stderr).toMatch(/read.only/i);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify that mail move is blocked for read-only accounts.
  it('should block mail move for read-only account', async () => {
    const result = await runCli(
      ['mail', 'move', 'fake-msg-id', '--folder', 'archive', '--account', TEST_ALIAS],
      { timeout: 10_000 },
    );
    expect(result.code).not.toBe(0);
    expect(result.stderr).toMatch(/read.only/i);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify that mail flag is blocked for read-only accounts.
  it('should block mail flag for read-only account', async () => {
    const result = await runCli(
      ['mail', 'flag', 'fake-msg-id', '--account', TEST_ALIAS],
      { timeout: 10_000 },
    );
    expect(result.code).not.toBe(0);
    expect(result.stderr).toMatch(/read.only/i);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify that mail mark-read is blocked for read-only accounts.
  it('should block mail mark-read for read-only account', async () => {
    const result = await runCli(
      ['mail', 'mark-read', 'fake-msg-id', '--account', TEST_ALIAS],
      { timeout: 10_000 },
    );
    expect(result.code).not.toBe(0);
    expect(result.stderr).toMatch(/read.only/i);
  }, E2E_TEST_TIMEOUT);

  // ── write guard: calendar commands ──────────────────────────────────────

  // WHAT: Verify that calendar delete is blocked for read-only accounts.
  it('should block calendar delete for read-only account', async () => {
    const result = await runCli(
      ['calendar', 'delete', 'fake-event-id', '--account', TEST_ALIAS],
      { timeout: 10_000 },
    );
    expect(result.code).not.toBe(0);
    expect(result.stderr).toMatch(/read.only/i);
  }, E2E_TEST_TIMEOUT);

  // ── account set: mode change ────────────────────────────────────────────

  // WHAT: Change a read-only account to full mode.
  // WHY: Users may need to upgrade an account's permissions later.
  // EXPECTED: Exit 0, mentions re-login
  it('should change account mode to full', async () => {
    const result = await runCli(
      ['account', 'set', TEST_ALIAS, '--mode', 'full'],
      { timeout: 10_000 },
    );
    expect(result.code).toBe(0);
    // Verify the mode changed
    const listResult = await runCli(
      ['account', 'list', '--json'],
      { timeout: 10_000 },
    );
    const parsed = JSON.parse(listResult.stdout);
    const testAcct = parsed.accounts.find(a => a.alias === TEST_ALIAS);
    expect(testAcct.mode).toBe('full');
  }, E2E_TEST_TIMEOUT);

  // WHAT: Change an account back to read-only with --read-only flag.
  // WHY: Verify the shorthand flag works the same as --mode read-only.
  it('should change account to read-only with --read-only flag', async () => {
    const result = await runCli(
      ['account', 'set', TEST_ALIAS, '--read-only'],
      { timeout: 10_000 },
    );
    expect(result.code).toBe(0);
    // Verify it's read-only again
    const listResult = await runCli(
      ['account', 'list', '--json'],
      { timeout: 10_000 },
    );
    const parsed = JSON.parse(listResult.stdout);
    const testAcct = parsed.accounts.find(a => a.alias === TEST_ALIAS);
    expect(testAcct.mode).toBe('read-only');
  }, E2E_TEST_TIMEOUT);

}, E2E_SUITE_TIMEOUT);
