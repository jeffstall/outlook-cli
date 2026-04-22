/**
 * Integration tests: local-only commands (no Graph API calls required).
 *
 * WHAT THIS TESTS:
 *   Commands that work without network access or Microsoft authentication:
 *   - `account list` — lists configured accounts from accounts.json
 *   - `auth status` — shows authentication state for the current account
 *   - `log search` — queries the local SQLite operations log
 *   - `log summary` — aggregates operation statistics
 *   - `doctor` — runs diagnostic checks (config files, auth state, connectivity)
 *
 * WHY THIS TEST EXISTS:
 *   These commands are the user's first line of debugging when something goes
 *   wrong. They must work reliably even when:
 *   - The network is down (no Graph API access)
 *   - Authentication has expired
 *   - The configuration is partially broken
 *
 *   The doctor command is especially important — it's the "health check" that
 *   users and agents run to diagnose problems. Its JSON output must be consistent
 *   between Node.js and C# runtimes so automated tools can parse it.
 *
 * CROSS-RUNTIME NOTES:
 *   - Doctor JSON output: both runtimes return { checks: [{ name, status, message }] }.
 *     Status values: Node.js uses "pass"/"fail", C# uses "pass"/"fail"/"ok"/"warn".
 *     Tests accept all four values.
 *   - The doctor command had a C# bug where it didn't support --json at all.
 *     Fixed by adding JsonArray output in Program.cs doctor command handler.
 *   - Log commands read from ~/.outlook-cli/outlook-cli.db (SQLite). If no
 *     operations have been logged yet, they return empty arrays (not errors).
 *
 * DEBUGGING FAILURES:
 *   - "account list" fails → accounts.json may be missing or malformed. Check
 *     ~/.outlook-cli/accounts.json manually.
 *   - "auth status" fails → The --json flag may not be supported in the current
 *     runtime. Check CLI command registration.
 *   - "log search" fails with parse error → SQLite database may not exist yet.
 *     Run any Graph command first to create it.
 *   - "doctor" returns exit code 1 → Expected if some checks fail (e.g., auth
 *     expired). The test checks for valid JSON output, not exit code 0.
 *
 * @see src/node/db/database.js — SQLite operations database
 * @see src/node/db/logger.js — operation logging
 * @see src/node/cli/index.js — doctor command (Node.js)
 * @see src/dotnet/Program.cs — doctor command (C#)
 */

import { expect, it } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
} from './helpers.js';

describeE2E('local-only commands (E2E)', () => {
  // ── account list ──────────────────────────────────────────────────────

  // WHAT: List all configured accounts and verify JSON structure.
  // WHY: This is how users and agents discover available accounts.
  //   The response must have an "accounts" object (dictionary keyed by alias).
  it('should list accounts in JSON format', async () => {
    const result = await runCli(
      ['account', 'list', '--json'],
      { timeout: 15_000 },
    );
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    expect(parsed).toHaveProperty('accounts');
    expect(typeof parsed.accounts).toBe('object');
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify at least one account is configured (the test account).
  // WHY: Integration tests require a configured account. If this fails,
  //   the test environment is not set up correctly.
  it('should include at least one configured account', async () => {
    const result = await runCli(
      ['account', 'list', '--json'],
      { timeout: 15_000 },
    );
    const parsed = JSON.parse(result.stdout);
    expect(Object.keys(parsed.accounts).length).toBeGreaterThan(0);
  }, E2E_TEST_TIMEOUT);

  // ── auth status ───────────────────────────────────────────────────────

  // WHAT: Check auth status for the current account.
  // WHY: Users run this to verify whether they need to re-authenticate.
  //   The response includes "account" (name) and "authenticated" (boolean).
  //   This works even without a valid token — it reports the state.
  it('should show auth status in JSON format', async () => {
    const result = await runCli(
      ['auth', 'status', '--json'],
      { timeout: 15_000 },
    );
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    expect(parsed).toHaveProperty('account');
    expect(parsed).toHaveProperty('authenticated');
  }, E2E_TEST_TIMEOUT);

  // ── log search ────────────────────────────────────────────────────────

  // WHAT: Search the operations log (SQLite) and verify it returns an array.
  // WHY: Operation logging tracks all CLI actions for debugging and auditing.
  //   This validates that the SQLite database is accessible and the log search
  //   query works. Results may be empty if no operations have been logged yet.
  it('should run log search and return results', async () => {
    const result = await runCli(
      ['log', 'search', '--json', '--limit', '5'],
      { timeout: 15_000 },
    );
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    expect(Array.isArray(parsed)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── log summary ───────────────────────────────────────────────────────

  // WHAT: Get operation statistics (total count, error count).
  // WHY: Users and agents use this for a quick health check — "how many errors
  //   happened recently?" The response must have "total" and "errors" fields.
  it('should run log summary and return stats', async () => {
    const result = await runCli(
      ['log', 'summary', '--json'],
      { timeout: 15_000 },
    );
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    expect(parsed).toHaveProperty('total');
    expect(parsed).toHaveProperty('errors');
  }, E2E_TEST_TIMEOUT);

  // ── doctor ────────────────────────────────────────────────────────────

  // WHAT: Run diagnostics and verify JSON output has an array of named checks.
  // WHY: Doctor is the primary troubleshooting tool. It checks:
  //   - Config file validity (accounts.json, config.json)
  //   - Authentication state (token cache exists and is valid)
  //   - Network connectivity to Graph API
  //   - Database accessibility (SQLite)
  // NOTE: Doctor may exit with code 1 if some checks fail (e.g., auth expired).
  //   The test validates JSON structure, not exit code, because a failing check
  //   is a valid and expected result — it means "something is wrong, here's what."
  it('should run doctor and return check results', async () => {
    const result = await runCli(
      ['doctor', '--json'],
      { timeout: 15_000 },
    );

    // Doctor may return exit code 1 if some checks fail, but should produce output
    const parsed = JSON.parse(result.stdout);
    expect(parsed).toHaveProperty('checks');
    expect(Array.isArray(parsed.checks)).toBe(true);
    expect(parsed.checks.length).toBeGreaterThan(0);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify each doctor check has name, status, and message fields.
  // WHY: Agents parse doctor output programmatically to determine system health.
  //   Every check must have all three fields for automated processing.
  //   Status values: "pass" (healthy), "fail" (broken), "warn" (degraded), "ok" (alias for pass).
  //   Both Node.js and C# runtimes must produce the same JSON structure.
  it('should show each doctor check with name, status, and message', async () => {
    const result = await runCli(
      ['doctor', '--json'],
      { timeout: 15_000 },
    );
    const parsed = JSON.parse(result.stdout);
    for (const check of parsed.checks) {
      expect(check).toHaveProperty('name');
      expect(check).toHaveProperty('status');
      expect(check).toHaveProperty('message');
      expect(['pass', 'fail', 'warn', 'ok']).toContain(check.status);
    }
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
