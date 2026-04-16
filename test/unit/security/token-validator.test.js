/**
 * Tests for src/node/security/token-validator.js — Defense-in-Depth Token Scope Validator
 *
 * This module validates every token before use to ensure it doesn't contain
 * dangerous application-level scopes (Mail.ReadWrite.All).
 *
 * Mail.Send is ALLOWED — users can send mail from their own account.
 * Mail.Send.Shared is also allowed for delegate send-on-behalf-of.
 *
 * These tests verify:
 * - JWT payload decoding (3-part base64url format)
 * - Graceful handling of opaque (non-JWT) tokens from personal Microsoft accounts
 * - Forbidden scope detection (Mail.ReadWrite.All)
 * - Allowed scopes (Mail.Send, Mail.Send.Shared)
 * - MSAL result validation (both scopes array and embedded JWT)
 * - Custom forbidden scope lists
 * - Edge cases: missing scp claim, empty scp, non-string input
 *
 * Related: src/node/graph/client.js (calls validateTokenScopes on every token)
 *          src/node/auth/msal-client.js (acquires tokens with safe scope list)
 */
import { describe, it, expect } from 'vitest';
import { decodeJwtPayload, checkScopes, validateTokenScopes } from '../../../src/node/security/token-validator.js';

/**
 * Helper: create a fake JWT with given payload.
 * Produces a 3-part base64url token with a fake signature.
 * Used to test JWT decoding without real cryptographic signing.
 */
function createFakeJwt(payload) {
  const header = Buffer.from(JSON.stringify({ alg: 'RS256', typ: 'JWT' })).toString('base64url');
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const signature = 'fake-signature';
  return `${header}.${body}.${signature}`;
}

describe('JWT Payload Decoder', () => {
  it('should decode a valid JWT payload', () => {
    const token = createFakeJwt({ sub: '123', name: 'Test User', scp: 'Mail.Read User.Read' });
    const payload = decodeJwtPayload(token);
    expect(payload.sub).toBe('123');
    expect(payload.name).toBe('Test User');
    expect(payload.scp).toBe('Mail.Read User.Read');
  });

  it('should return null for non-string input', () => {
    expect(decodeJwtPayload(null)).toBeNull();
    expect(decodeJwtPayload(undefined)).toBeNull();
    expect(decodeJwtPayload(123)).toBeNull();
  });

  it('should return null for empty string', () => {
    expect(decodeJwtPayload('')).toBeNull();
  });

  it('should return null for opaque tokens (non-JWT format)', () => {
    expect(decodeJwtPayload('only.two')).toBeNull();
    expect(decodeJwtPayload('no-dots')).toBeNull();
    expect(decodeJwtPayload('opaque-access-token-from-microsoft')).toBeNull();
  });
});

describe('Scope Checker', () => {
  it('should pass token with only safe scopes', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.ReadWrite Calendars.Read User.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
    expect(result.scopes).toContain('Mail.Read');
  });

  it('should allow token with Mail.Send (direct send)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send User.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  it('should allow token with Mail.Send.Shared (delegate send)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send.Shared' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  it('should reject token with Mail.ReadWrite.All', () => {
    const token = createFakeJwt({ scp: 'Mail.ReadWrite.All' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('Mail.ReadWrite.All');
  });

  it('should detect multiple forbidden scopes', () => {
    const token = createFakeJwt({ scp: 'Mail.ReadWrite.All Files.ReadWrite.All' });
    const result = checkScopes(token, ['Mail.ReadWrite.All', 'Files.ReadWrite.All']);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toHaveLength(2);
  });

  it('should handle empty scp claim', () => {
    const token = createFakeJwt({ scp: '' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  it('should handle missing scp claim', () => {
    const token = createFakeJwt({ sub: '123' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  it('should pass opaque (non-JWT) tokens', () => {
    const result = checkScopes('opaque-access-token');
    expect(result.valid).toBe(true);
    expect(result.opaque).toBe(true);
  });
});

describe('validateTokenScopes', () => {
  it('should not throw for safe JWT tokens', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Calendars.Read' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  it('should not throw for JWT tokens with Mail.Send (now allowed)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  it('should not throw for opaque (non-JWT) tokens', () => {
    expect(() => validateTokenScopes('opaque-token')).not.toThrow();
  });

  it('should validate MSAL result objects with safe scopes', () => {
    const result = { scopes: ['Mail.Read', 'Calendars.Read'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  it('should not throw for MSAL result objects with Mail.Send (now allowed)', () => {
    const result = { scopes: ['Mail.Read', 'Mail.Send'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  it('should check both scopes array and JWT in MSAL result', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.ReadWrite.All' });
    const result = { scopes: ['Mail.Read'], accessToken: token };
    expect(() => validateTokenScopes(result)).toThrow('SECURITY');
  });

  // Verify Mail.Send is now allowed (no longer a security invariant)
  it('should allow JWT token with Mail.Send in scp claim via validateTokenScopes', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send User.Read' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // Verify custom forbidden list overrides the defaults
  it('should respect a custom forbidden scopes list', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Calendars.ReadWrite' });
    // Custom list forbids Calendars.ReadWrite
    expect(() => validateTokenScopes(token, ['Calendars.ReadWrite'])).toThrow('SECURITY');
    expect(() => validateTokenScopes(token, ['Calendars.ReadWrite'])).toThrow('Calendars.ReadWrite');

    // Same token should pass with default forbidden list
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // Non-JWT opaque tokens must be handled gracefully — personal Microsoft
  // accounts return opaque tokens that can't be decoded
  it('should handle non-JWT opaque token gracefully in validateTokenScopes', () => {
    expect(() => validateTokenScopes('opaque-access-token-string')).not.toThrow();
    expect(() => validateTokenScopes('EwBIA...')).not.toThrow();
    expect(() => validateTokenScopes('a.b')).not.toThrow();
  });

  // Token with no scp claim should be treated as having no dangerous scopes
  it('should pass JWT token with no scp claim', () => {
    const token = createFakeJwt({ sub: 'user-123', aud: 'https://graph.microsoft.com' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // Verify case-insensitive scope matching (Microsoft may return mixed case)
  it('should detect forbidden scopes case-insensitively', () => {
    const token = createFakeJwt({ scp: 'mail.readwrite.all Mail.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('mail.readwrite.all');
  });

  // MSAL result with no accessToken — only scopes array is checked
  it('should validate MSAL result with no accessToken field', () => {
    const result = { scopes: ['Mail.Read', 'Calendars.Read'] };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  // MSAL result with Mail.Send in scopes array — now allowed
  it('should allow MSAL result when scopes array contains Mail.Send', () => {
    const cleanToken = createFakeJwt({ scp: 'Mail.Read' });
    const result = { scopes: ['Mail.Read', 'Mail.Send'], accessToken: cleanToken };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });
});
