/**
 * Integration tests: contacts search and alias management.
 *
 * WHAT THIS TESTS:
 *   - `contacts search <query>` — Graph People API search for contacts
 *   - `contacts alias set/list/remove` — local alias management (no Graph API)
 *
 * WHY THIS TEST EXISTS:
 *   Contacts are used by agents to resolve recipient names to email addresses.
 *   The alias system provides a local, offline-capable name→email mapping
 *   that works even when Graph contacts are empty (common for personal accounts).
 *
 *   Search tests validate the People API integration. Personal Microsoft accounts
 *   may have ZERO contacts (the People API searches across contacts, directory,
 *   and recent communications), so search tests handle empty results gracefully.
 *
 *   Alias tests validate the full CRUD lifecycle: set → list → overwrite → remove.
 *   Aliases are stored in ~/.outlook-cli/aliases.json (shared across runtimes).
 *
 * DEBUGGING FAILURES:
 *   - Search returns empty → Normal for personal accounts with no contacts.
 *     The test expects an array (possibly empty), not an error.
 *   - Alias tests fail → Check aliases.json file permissions and format.
 *   - "e2e-test-alias" left behind → afterAll cleanup failed. Delete manually:
 *     outlook-cli contacts alias remove e2e-test-alias-<timestamp>
 *
 * @see https://learn.microsoft.com/en-us/graph/api/people-list — People API
 * @see src/node/contacts/aliases.js — alias storage implementation
 */

import { expect, it, afterAll, beforeAll } from 'vitest';
import {
  describeE2E,
  runCliJson,
  runCli,
  throttle,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('contacts and aliases (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  // Use timestamp in alias nameto avoid collision with concurrent test runs.
  const testAliasName = `e2e-test-alias-${Date.now()}`;
  const testAliasEmail = 'e2e-test@example.com';

  afterAll(async () => {
    // Best-effort cleanup — remove the test alias if it still exists.
    try {
      await runCli(['contacts', 'alias', 'remove', testAliasName, '--json'], { timeout: 10_000 });
    } catch { /* best-effort */ }
  }, E2E_SUITE_TIMEOUT);

  // ── contacts search ───────────────────────────────────────────────────

  // WHAT: Search for contacts with a common term ("test").
  // WHY: Validates the People API integration returns a JSON array.
  //   Personal accounts may return [] — that's a valid response, not an error.
  // @see https://learn.microsoft.com/en-us/graph/api/people-list
  it('should return search results as an array (may be empty)', async () => {
    const result = await runCliJson(['contacts', 'search', 'test']);
    expect(Array.isArray(result)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Verify --top limits contact search results.
  // WHY: Same pagination validation as mail — $top must be forwarded to the API.
  it('should accept --top option on search', async () => {
    await throttle();
    const result = await runCliJson(['contacts', 'search', 'a', '--top', '2']);
    expect(Array.isArray(result)).toBe(true);
    expect(result.length).toBeLessThanOrEqual(2);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Run search without a query argument.
  // WHY: CLI should reject this with a clear error, not send an empty $search to Graph.
  it('should error on search without query', async () => {
    const result = await runCli(
      ['contacts', 'search', '--json'],
      { timeout: 15_000 },
    );
    const output = result.stdout + result.stderr;
    expect(output.toLowerCase()).toMatch(/required|error|query/);
  }, E2E_TEST_TIMEOUT);

  // ── contacts alias set/list/remove ────────────────────────────────────
  // These tests run in order, building on each other's state:
  //   set → list (verify exists) → overwrite (update email) → remove (verify gone)

  // WHAT: Create a new alias mapping testAliasName → testAliasEmail.
  // WHY: Validates the alias set command writes to aliases.json correctly.
  //   The returned object should echo back both the name and email.
  it('should set a new alias', async () => {
    await throttle();
    const result = await runCliJson([
      'contacts', 'alias', 'set', testAliasName, testAliasEmail,
    ]);
    expect(result.name).toBe(testAliasName);
    expect(result.email).toBe(testAliasEmail);
  }, E2E_TEST_TIMEOUT);

  // WHAT: List all aliases and verify our test alias appears.
  // WHY: Validates that alias set actually persisted to aliases.json and that
  //   alias list reads the file correctly. Cross-checks name AND email.
  it('should list aliases and find the test alias', async () => {
    const result = await runCliJson(['contacts', 'alias', 'list']);
    const list = Array.isArray(result) ? result : [];
    const found = list.find((a) => a.name === testAliasName);
    expect(found).toBeTruthy();
    expect(found.email).toBe(testAliasEmail);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Overwrite the existing alias with a new email address.
  // WHY: Validates upsert semantics — set should update, not duplicate.
  it('should overwrite an existing alias', async () => {
    const newEmail = 'updated@example.com';
    const result = await runCliJson([
      'contacts', 'alias', 'set', testAliasName, newEmail,
    ]);
    expect(result.email).toBe(newEmail);
  }, E2E_TEST_TIMEOUT);

  // WHAT: Remove the alias and verify it's gone from the list.
  // WHY: Complete CRUD lifecycle — ensures no orphaned entries in aliases.json.
  it('should remove an alias', async () => {
    const result = await runCliJson([
      'contacts', 'alias', 'remove', testAliasName,
    ]);
    expect(result.name).toBe(testAliasName);

    // Verify it's gone
    const list = await runCliJson(['contacts', 'alias', 'list']);
    const found = (Array.isArray(list) ? list : []).find((a) => a.name === testAliasName);
    expect(found).toBeFalsy();
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
