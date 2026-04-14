/**
 * Tests for the contacts Graph API wrapper (src/node/graph/contacts.js).
 *
 * The contacts module implements dual-source contact search:
 *   1. Personal contacts: GET /me/contacts?$filter=startswith(displayName, 'query')
 *   2. People API: GET /me/people?$search="query"
 *
 * Results are merged with contacts taking priority, deduplicated by primary
 * email (case-insensitive), and contacts without email addresses are excluded.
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

// ── Helper: mock Graph client ───────────────────────────────────────────

function createMockClient() {
  return {
    userPath: '/me',
    get: vi.fn(),
    post: vi.fn(),
    patch: vi.fn(),
    delete: vi.fn(),
  };
}

// ── Dual-source search ──────────────────────────────────────────────────

describe('searchContacts', () => {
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

  it('should use $search on people endpoint', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] })
      .mockResolvedValueOnce({ value: [] });

    await searchContacts(client, 'Jane');

    const peopleUrl = client.get.mock.calls[1][0];
    expect(peopleUrl).toContain('$search=');
  });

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

  it('should default top to 25', async () => {
    const client = createMockClient();
    client.get
      .mockResolvedValueOnce({ value: [] })
      .mockResolvedValueOnce({ value: [] });

    await searchContacts(client, 'Test');

    expect(client.get.mock.calls[0][0]).toContain('$top=25');
  });
});

// ── Deduplication ───────────────────────────────────────────────────────

describe('deduplication', () => {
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

// ── 403 graceful fallback ───────────────────────────────────────────────

describe('403 handling', () => {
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

  it('should return empty array when both APIs fail', async () => {
    const client = createMockClient();
    client.get
      .mockRejectedValueOnce(new Error('Contacts fail'))
      .mockRejectedValueOnce(new Error('People fail'));

    const results = await searchContacts(client, 'Nobody');
    expect(results).toEqual([]);
  });
});

// ── Merge behavior ──────────────────────────────────────────────────────

describe('merge behavior', () => {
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
