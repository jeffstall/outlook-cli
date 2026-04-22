/**
 * Tests for the contacts Graph API wrapper (src/node/graph/contacts.js).
 *
 * The contacts module implements dual-source contact search:
 * 1. Personal contacts: GET /me/contacts?$filter=startswith(displayName, 'query')
 * 2. People API: GET /me/people?$search="query"
 *
 * Results are merged with contacts taking priority, deduplicated by primary email
 * (case-insensitive), and contacts without email addresses are excluded.
 *
 * These tests verify:
 * - Both endpoints are queried in parallel
 * - Source tagging ("contacts" vs "people") for UI display
 * - OData $filter/$search construction and $top parameter
 * - Deduplication by primary email (contacts win on conflicts)
 * - Graceful 403 fallback (People API unavailable for personal accounts)
 * - Empty/null emailAddresses filtering
 * - Merge behavior with distinct vs overlapping results
 *
 * Related: src/node/graph/client.js (HTTP transport)
 */

import { describe, it, expect, vi, beforeEach } from 'vitest';
import { searchContacts } from '../../../src/node/graph/contacts.js';

// ── Helper: mock Graph client ────────────────────────────────────────────────

function createMockClient() {
  return {
    userPath: '/me',
    get: vi.fn(),
    post: vi.fn(),
    patch: vi.fn(),
    delete: vi.fn(),
  };
}

// ── Dual-source search ───────────────────────────────────────────────────────

describe('searchContacts', () => {
  // WHY: Establishes the fundamental dual-source architecture — contacts and People API are
  // queried in parallel. If this fails, only one source is being hit, cutting search coverage and
  // breaking the merge/dedup contract.
  it('should query both /contacts and /people endpoints', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] }) // contacts
      .mockResolvedValueOnce({ value: [] }); // people

    await searchContacts(client, 'Alice');

    expect(client.get).toHaveBeenCalledTimes(2);
    const urls = client.get.mock.calls.map(c => c[0]);
    expect(urls[0]).toContain('/contacts');
    expect(urls[1]).toContain('/people');
  });

  // WHY: The UI displays provenance ("contacts" vs "people") so users know where a result came
  // from. If tagging is wrong, deduplication priority breaks too — contacts must win over people
  // on email collisions.
  it('should tag contacts results with source "contacts"', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'Alice', emailAddresses: [{ address: 'alice@test.com' }] }],
      })
      .mockResolvedValueOnce({ value: [] });

    const results = await searchContacts(client, 'Alice');
    expect(results[0].source).toBe('contacts');
  });

  // WHY: Mirrors the contacts tagging test for the People API source. A missing or incorrect
  // "people" tag would make it impossible to distinguish organizational directory hits from
  // personal contacts in output.
  it('should tag people results with source "people"', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] })
      .mockResolvedValueOnce({
        value: [{ id: 'p1', displayName: 'Bob', emailAddresses: [{ address: 'bob@corp.com' }] }],
      });

    const results = await searchContacts(client, 'Bob');
    expect(results[0].source).toBe('people');
  });

  // WHY: The Contacts API requires OData $filter with startswith() — it does NOT support $search.
  // Using the wrong query syntax returns zero results silently, making contact search appear
  // broken with no error.
  it('should use $filter with startswith on contacts endpoint', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] })
      .mockResolvedValueOnce({ value: [] });

    await searchContacts(client, 'John');

    const contactsUrl = client.get.mock.calls[0][0];
    expect(contactsUrl).toContain('$filter=');
    expect(contactsUrl).toContain('startswith');
    expect(contactsUrl).toContain('displayName');
  });

  // WHY: The People API uses $search (free-text) not $filter. This is the opposite of the
  // contacts endpoint. Swapping them would cause 400 errors or empty results from both endpoints
  // simultaneously.
  it('should use $search on people endpoint', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] })
      .mockResolvedValueOnce({ value: [] });

    await searchContacts(client, 'Jane');

    const peopleUrl = client.get.mock.calls[1][0];
    expect(peopleUrl).toContain('$search=');
  });

  // WHY: $top controls result set size on both endpoints. If the caller- specified limit isn't
  // forwarded, Graph returns its own default (10 for People), silently truncating results below
  // what the user requested.
  it('should respect top option', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] })
      .mockResolvedValueOnce({ value: [] });

    await searchContacts(client, 'Test', { top: 10 });

    const urls = client.get.mock.calls.map(c => c[0]);
    expect(urls[0]).toContain('$top=10');
    expect(urls[1]).toContain('$top=10');
  });

  // WHY: Without an explicit --top flag, 25 is the sane default that balances coverage against
  // response time. If the default changes or disappears, users get either too few results or
  // unnecessarily slow queries.
  it('should default top to 25', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] })
      .mockResolvedValueOnce({ value: [] });

    await searchContacts(client, 'Test');

    expect(client.get.mock.calls[0][0]).toContain('$top=25');
  });
});

// ── Deduplication ────────────────────────────────────────────────────────────

describe('deduplication', () => {
  // WHY: The same person often appears in both Contacts and People with different casing
  // (alice@test.com vs ALICE@TEST.COM). Without case- insensitive dedup, users see duplicate
  // entries for the same mailbox. Contacts must win because they represent user-curated data.
  it('should deduplicate by primary email (case-insensitive)', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'Alice', emailAddresses: [{ address: 'alice@test.com' }] }],
      })
      .mockResolvedValueOnce({
        value: [{ id: 'p1', displayName: 'Alice Smith', emailAddresses: [{ address: 'ALICE@TEST.COM' }] }],
      });

    const results = await searchContacts(client, 'Alice');
    expect(results).toHaveLength(1);
    expect(results[0].source).toBe('contacts'); // contacts win
  });

  // WHY: Same display name but different emails are genuinely distinct entries (e.g., personal vs
  // work address). Overly aggressive dedup on name alone would silently drop valid results and
  // hide reachable addresses.
  it('should keep contacts with different emails', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'Alice', emailAddresses: [{ address: 'alice@personal.com' }] }],
      })
      .mockResolvedValueOnce({
        value: [{ id: 'p1', displayName: 'Alice', emailAddresses: [{ address: 'alice@work.com' }] }],
      });

    const results = await searchContacts(client, 'Alice');
    expect(results).toHaveLength(2);
  });

  // WHY: A contact with an empty emailAddresses array is unusable for composing mail. Including
  // it would cause downstream failures when the user tries to send to a result with no address to
  // resolve.
  it('should exclude results without email addresses', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'No Email', emailAddresses: [] }],
      })
      .mockResolvedValueOnce({ value: [] });

    const results = await searchContacts(client, 'No');
    expect(results).toHaveLength(0);
  });

  // WHY: Graph API may omit the emailAddresses property entirely (undefined/ null), not just
  // return an empty array. This is the null-guard counterpart to the empty-array test — both must
  // be filtered to avoid TypeError crashes.
  it('should exclude results with null emailAddresses', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'Null Email' }],
      })
      .mockResolvedValueOnce({ value: [] });

    const results = await searchContacts(client, 'Null');
    expect(results).toHaveLength(0);
  });
});

// ── 403 graceful fallback ────────────────────────────────────────────────────

describe('403 handling', () => {
  // WHY: Personal Microsoft accounts lack People API permissions and get 403. This is the most
  // common failure mode in production. The function must degrade gracefully to contacts-only
  // results, not throw or return empty.
  it('should return contacts when People API throws 403', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'Alice', emailAddresses: [{ address: 'a@t.com' }] }],
      })
      .mockRejectedValueOnce(Object.assign(new Error('Forbidden'), { statusCode: 403 }));

    const results = await searchContacts(client, 'Alice');
    expect(results).toHaveLength(1);
    expect(results[0].source).toBe('contacts');
  });

  // WHY: Symmetry test — if Contacts fails but People succeeds, results must still be returned.
  // This covers transient API errors and ensures the parallel-fetch design doesn't let one
  // failure poison the entire search.
  it('should return people when contacts API throws', async () => {
    const client = createMockClient();
    client.get
      .mockRejectedValueOnce(new Error('Contacts unavailable'))
      .mockResolvedValueOnce({
        value: [{ id: 'p1', displayName: 'Bob', emailAddresses: [{ address: 'b@t.com' }] }],
      });

    const results = await searchContacts(client, 'Bob');
    expect(results).toHaveLength(1);
    expect(results[0].source).toBe('people');
  });

  // WHY: When both sources fail, the function must return [] rather than throw. Callers (e.g.,
  // --to tab-completion) treat empty results as "no matches found" — an unhandled exception would
  // crash the CLI mid-compose.
  it('should return empty array when both APIs fail', async () => {
    const client = createMockClient();
    client.get
      .mockRejectedValueOnce(new Error('Contacts fail'))
      .mockRejectedValueOnce(new Error('People fail'));

    const results = await searchContacts(client, 'Nobody');
    expect(results).toEqual([]);
  });
});

// ── Merge behavior ───────────────────────────────────────────────────────────

describe('merge behavior', () => {
  // WHY: Validates the happy-path merge — distinct results from both sources appear together in
  // the output. If this fails, one source is being dropped entirely, defeating the purpose of
  // dual-source search.
  it('should merge contacts and people results', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'Alice', emailAddresses: [{ address: 'a@t.com' }] }],
      })
      .mockResolvedValueOnce({
        value: [{ id: 'p1', displayName: 'Bob', emailAddresses: [{ address: 'b@t.com' }] }],
      });

    const results = await searchContacts(client, 'search');
    expect(results).toHaveLength(2);
  });

  // WHY: When both sources return the same email, the contact version must survive because it
  // carries user-curated metadata (custom display name, notes, etc.). If people wins, the user's
  // manual edits are silently lost.
  it('should give contacts priority over people on duplicates', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({
        value: [{ id: 'c1', displayName: 'Alice Contact', emailAddresses: [{ address: 'same@t.com' }] }],
      })
      .mockResolvedValueOnce({
        value: [{ id: 'p1', displayName: 'Alice People', emailAddresses: [{ address: 'same@t.com' }] }],
      });

    const results = await searchContacts(client, 'Alice');
    expect(results).toHaveLength(1);
    expect(results[0].displayName).toBe('Alice Contact');
    expect(results[0].source).toBe('contacts');
  });
});
