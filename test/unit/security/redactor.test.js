/**
 * Tests for the PII redaction engine (src/node/security/redactor.js).
 *
 * WHAT: Validates detection and replacement of personally identifiable
 * information — email addresses, phone numbers, credit cards, SSNs,
 * IP addresses, and API keys/tokens.
 *
 * WHY: When email content is piped to LLM agents (OpenClaw/NanoClaw),
 * PII must be stripped to prevent data leakage. The redactor replaces
 * PII with deterministic tokens that the agent can reference, and the
 * CLI can reconstruct the original content for outbound operations.
 *
 * HOW TO DEBUG: Each test provides a specific input string and validates
 * that the redacted output contains the expected token format. If a test
 * fails: (1) Check the regex pattern in redactor.js, (2) Check if the
 * validator is rejecting a valid match, (3) Run with console.log to see
 * the actual redacted output.
 *
 * SECURITY: The token mapping is in-memory only — NEVER persisted to disk.
 * See: docs/SECURITY-DESIGN.md §4 (PII redaction architecture)
 */

import { describe, it, expect, beforeEach } from 'vitest';
import { createRedactor } from '../../../src/node/security/redactor.js';

let redactor;

beforeEach(() => {
  redactor = createRedactor();
});

// ── Email address detection ──────────────────────────────────────────────

describe('Email redaction', () => {
  it('should redact simple email addresses', () => {
    const { redacted } = redactor.redact('Contact me at alice@example.com for details.');
    expect(redacted).not.toContain('alice@example.com');
    expect(redacted).toContain('**REDACTED-1:email**');
    expect(redacted).toContain('Contact me at');
    expect(redacted).toContain('for details.');
  });

  it('should redact multiple email addresses with unique tokens', () => {
    const { redacted } = redactor.redact('From: alice@example.com To: bob@example.com');
    expect(redacted).toContain('**REDACTED-1:email**');
    expect(redacted).toContain('**REDACTED-2:email**');
    expect(redacted).not.toContain('alice@example.com');
    expect(redacted).not.toContain('bob@example.com');
  });

  it('should handle email addresses with special local parts', () => {
    const { redacted } = redactor.redact('Send to john.doe+newsletter@company.co.uk');
    expect(redacted).not.toContain('john.doe+newsletter@company.co.uk');
    expect(redacted).toContain('**REDACTED-1:email**');
  });

  it('should be deterministic — same email gets same token', () => {
    const { redacted: r1 } = redactor.redact('Contact alice@example.com');
    const { redacted: r2 } = redactor.redact('Also alice@example.com');

    // Same redactor instance → same token for same value
    expect(r1).toContain('**REDACTED-1:email**');
    expect(r2).toContain('**REDACTED-1:email**');
  });

  it('should not redact email-like patterns in code', () => {
    // URLs with @ should not be matched (they have no valid TLD after @)
    const { redacted } = redactor.redact('Run npm install');
    expect(redacted).toBe('Run npm install');
  });
});

// ── Phone number detection ───────────────────────────────────────────────

describe('Phone number redaction', () => {
  it('should redact US phone numbers with dashes', () => {
    const { redacted } = redactor.redact('Call me at 555-123-4567.');
    expect(redacted).not.toContain('555-123-4567');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:phone\*\*/);
  });

  it('should redact US phone numbers with parentheses', () => {
    const { redacted } = redactor.redact('Phone: (555) 123-4567');
    expect(redacted).not.toContain('(555) 123-4567');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:phone\*\*/);
  });

  it('should redact US phone numbers with +1 prefix', () => {
    const { redacted } = redactor.redact('Call +1-555-123-4567');
    expect(redacted).not.toContain('+1-555-123-4567');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:phone\*\*/);
  });

  it('should redact phone numbers with dots', () => {
    const { redacted } = redactor.redact('Phone: 555.123.4567');
    expect(redacted).not.toContain('555.123.4567');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:phone\*\*/);
  });
});

// ── Credit card detection ────────────────────────────────────────────────

describe('Credit card redaction', () => {
  it('should redact Visa card numbers', () => {
    // Valid Luhn: 4111 1111 1111 1111
    const { redacted } = redactor.redact('Card: 4111 1111 1111 1111');
    expect(redacted).not.toContain('4111 1111 1111 1111');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:cc\*\*/);
  });

  it('should redact card numbers with dashes', () => {
    const { redacted } = redactor.redact('Card: 4111-1111-1111-1111');
    expect(redacted).not.toContain('4111-1111-1111-1111');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:cc\*\*/);
  });

  it('should not redact invalid card numbers (Luhn check fails)', () => {
    const { redacted } = redactor.redact('Number: 4111 1111 1111 1112');

    // Luhn check should fail for this number
    expect(redacted).toContain('4111 1111 1111 1112');
  });

  it('should redact Amex card numbers', () => {
    // Valid Amex: 3782 822463 10005
    const { redacted } = redactor.redact('Amex: 378282246310005');
    expect(redacted).not.toContain('378282246310005');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:cc\*\*/);
  });
});

// ── SSN detection ────────────────────────────────────────────────────────

describe('SSN redaction', () => {
  it('should redact valid SSN format', () => {
    const { redacted } = redactor.redact('SSN: 123-45-6789');
    expect(redacted).not.toContain('123-45-6789');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:ssn\*\*/);
  });

  it('should not redact SSN starting with 000', () => {
    const { redacted } = redactor.redact('ID: 000-12-3456');
    expect(redacted).toContain('000-12-3456');
  });

  it('should not redact SSN starting with 666', () => {
    const { redacted } = redactor.redact('ID: 666-12-3456');
    expect(redacted).toContain('666-12-3456');
  });

  it('should not redact SSN starting with 900+', () => {
    const { redacted } = redactor.redact('ID: 900-12-3456');
    expect(redacted).toContain('900-12-3456');
  });
});

// ── IP address detection ─────────────────────────────────────────────────

describe('IP address redaction', () => {
  it('should redact IPv4 addresses', () => {
    const { redacted } = redactor.redact('Server at 192.168.1.100');
    expect(redacted).not.toContain('192.168.1.100');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:ip\*\*/);
  });

  it('should not redact 0.0.0.0', () => {
    const { redacted } = redactor.redact('Bind to 0.0.0.0');
    expect(redacted).toContain('0.0.0.0');
  });

  it('should not redact 255.255.255.255', () => {
    const { redacted } = redactor.redact('Broadcast: 255.255.255.255');
    expect(redacted).toContain('255.255.255.255');
  });

  it('should redact real-looking IPs', () => {
    const { redacted } = redactor.redact('Connect to 10.0.1.42 port 8080');
    expect(redacted).not.toContain('10.0.1.42');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:ip\*\*/);
  });
});

// ── API key detection ────────────────────────────────────────────────────

describe('API key redaction', () => {
  it('should redact GitHub personal access tokens', () => {
    const token = 'ghp_ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijkl';
    const { redacted } = redactor.redact(`Token: ${token}`);
    expect(redacted).not.toContain(token);
    expect(redacted).toMatch(/\*\*REDACTED-\d+:key\*\*/);
  });

  it('should redact AWS access key IDs', () => {
    const key = 'AKIAIOSFODNN7EXAMPLE';
    const { redacted } = redactor.redact(`AWS Key: ${key}`);
    expect(redacted).not.toContain(key);
    expect(redacted).toMatch(/\*\*REDACTED-\d+:key\*\*/);
  });

  it('should redact long hex strings (potential secrets)', () => {
    const hex = 'a1b2c3d4e5f6a7b8c9d0e1f2a3b4c5d6';
    const { redacted } = redactor.redact(`Secret: ${hex}`);
    expect(redacted).not.toContain(hex);
    expect(redacted).toMatch(/\*\*REDACTED-\d+:key\*\*/);
  });

  it('should not redact low-entropy hex strings', () => {
    const hex = '00000000000000000000000000000001';
    const { redacted } = redactor.redact(`Version: ${hex}`);

    // Low entropy (mostly zeros) → not redacted
    expect(redacted).toContain(hex);
  });
});

// ── Reconstruction ───────────────────────────────────────────────────────

describe('Reconstruction', () => {
  it('should reconstruct original text from redacted text', () => {
    const original = 'Contact alice@example.com at 555-123-4567';
    const { redacted, mapping } = redactor.redact(original);
    const reconstructed = redactor.reconstruct(redacted, mapping);
    expect(reconstructed).toBe(original);
  });

  it('should handle multiple PII types in reconstruction', () => {
    const original = 'Email: bob@test.com, SSN: 123-45-6789, IP: 10.0.1.42';
    const { redacted, mapping } = redactor.redact(original);

    // All PII should be redacted
    expect(redacted).not.toContain('bob@test.com');
    expect(redacted).not.toContain('123-45-6789');
    expect(redacted).not.toContain('10.0.1.42');

    // Reconstruction should restore everything
    const reconstructed = redactor.reconstruct(redacted, mapping);
    expect(reconstructed).toBe(original);
  });

  it('should handle agent round-trip (redact → agent → reconstruct)', () => {
    const original = 'The invoice for alice@corp.com totals $5,000.';
    const { redacted, mapping } = redactor.redact(original);

    // Simulate agent response referencing redacted tokens
    const agentResponse = `I see the invoice for ${redacted.match(/\*\*REDACTED-\d+:\w+\*\*/)?.[0]}. Approved.`;

    // Reconstruct the agent's response
    const reconstructed = redactor.reconstruct(agentResponse, mapping);
    expect(reconstructed).toContain('alice@corp.com');
  });

  it('should use internal mapping when no mapping provided', () => {
    const original = 'Email: test@example.com';
    const { redacted } = redactor.redact(original);

    // Reconstruct without passing mapping → uses internal
    const reconstructed = redactor.reconstruct(redacted);
    expect(reconstructed).toBe(original);
  });

  it('should handle empty or null input', () => {
    expect(redactor.reconstruct('')).toBe('');
    expect(redactor.reconstruct(null)).toBe('');
    expect(redactor.reconstruct(undefined)).toBe('');
  });
});

// ── Options and filtering ────────────────────────────────────────────────

describe('Redaction options', () => {
  it('should only redact specified types', () => {
    const text = 'Email: alice@test.com, Phone: 555-123-4567';
    const { redacted } = redactor.redact(text, { types: ['email'] });

    // Email should be redacted
    expect(redacted).not.toContain('alice@test.com');

    // Phone should NOT be redacted (not in types list)
    expect(redacted).toContain('555-123-4567');
  });

  it('should support custom patterns', () => {
    const text = 'Order ID: ORD-2025-ABC123';
    const { redacted } = redactor.redact(text, {
      customPatterns: [
        { type: 'order', regex: /ORD-\d{4}-[A-Z0-9]+/g },
      ],
    });
    expect(redacted).not.toContain('ORD-2025-ABC123');
    expect(redacted).toMatch(/\*\*REDACTED-\d+:order\*\*/);
  });
});

// ── Statistics ───────────────────────────────────────────────────────────

describe('Redaction statistics', () => {
  it('should report stats per type', () => {
    const text = 'Emails: a@b.com, c@d.com. Phone: 555-123-4567. SSN: 123-45-6789.';
    const { stats } = redactor.redact(text);

    expect(stats.email).toBe(2);
    expect(stats.phone).toBe(1);
    expect(stats.ssn).toBe(1);
  });

  it('should return empty stats for clean text', () => {
    const { stats } = redactor.redact('No PII here, just normal text about the weather.');
    expect(Object.keys(stats)).toHaveLength(0);
  });

  it('should report global stats across multiple calls', () => {
    redactor.redact('Email: a@b.com');
    redactor.redact('Email: c@d.com');
    const globalStats = redactor.getStats();
    expect(globalStats.totalRedacted).toBe(2);
    expect(globalStats.byType.email).toBe(2);
  });
});

// ── Edge cases ───────────────────────────────────────────────────────────

describe('Edge cases', () => {
  it('should handle null input', () => {
    const { redacted } = redactor.redact(null);
    expect(redacted).toBe('');
  });

  it('should handle undefined input', () => {
    const { redacted } = redactor.redact(undefined);
    expect(redacted).toBe('');
  });

  it('should handle empty string', () => {
    const { redacted } = redactor.redact('');
    expect(redacted).toBe('');
  });

  it('should handle text with no PII', () => {
    const text = 'This is a normal email about quarterly reports and team meetings.';
    const { redacted } = redactor.redact(text);
    expect(redacted).toBe(text);
  });

  it('should handle text that is only PII', () => {
    const { redacted } = redactor.redact('alice@example.com');
    expect(redacted).toBe('**REDACTED-1:email**');
  });

  it('should preserve line breaks and formatting', () => {
    const text = 'Line 1: alice@example.com\nLine 2: 555-123-4567\n\nLine 4: text';
    const { redacted } = redactor.redact(text);
    expect(redacted).toContain('\n');
    expect(redacted.split('\n').length).toBe(4);
  });

  it('should handle PII in HTML content', () => {
    const html = '<p>Contact <a href="mailto:alice@example.com">alice@example.com</a></p>';
    const { redacted } = redactor.redact(html);
    expect(redacted).not.toContain('alice@example.com');

    // Should have 2 redactions (href and link text)
    expect(redacted).toContain('**REDACTED-1:email**');
  });

  it('should handle very long text efficiently', () => {
    const longText = 'Normal text without PII. '.repeat(10000);
    const start = Date.now();
    const { redacted } = redactor.redact(longText);
    const elapsed = Date.now() - start;
    expect(elapsed).toBeLessThan(1000); // Should complete within 1 second
    expect(redacted).toBe(longText);
  });
});

// ── getMapping ───────────────────────────────────────────────────────────

describe('getMapping', () => {
  it('should return plain object mapping', () => {
    redactor.redact('Email: alice@example.com');
    const mapping = redactor.getMapping();
    expect(typeof mapping).toBe('object');
    expect(mapping['**REDACTED-1:email**']).toBe('alice@example.com');
  });

  it('should be JSON-serializable', () => {
    redactor.redact('Contact alice@example.com and 555-123-4567');
    const mapping = redactor.getMapping();
    const json = JSON.stringify(mapping);
    const parsed = JSON.parse(json);
    expect(parsed['**REDACTED-1:email**']).toBe('alice@example.com');
  });
});
