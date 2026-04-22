/**
 * Tests for src/node/security/token-validator.js — Defense-in-Depth Token Scope Validator
 *
 * PURPOSE:
 *   Ensures the defense-in-depth scope validator correctly blocks tokens that
 *   carry the forbidden Mail.ReadWrite.All scope (application-level access to
 *   ALL mailboxes), while allowing legitimate scopes like Mail.Send and
 *   Mail.Send.Shared. This validator runs on EVERY token acquisition in
 *   GraphClient.getToken() — if these tests break, no Graph API calls will
 *   succeed (or worse, dangerous scopes could slip through).
 *
 * WHAT IS TESTED:
 *   - decodeJwtPayload(): base64url decoding of the 3-part JWT structure
 *   - checkScopes(): forbidden-scope detection against the decoded `scp` claim
 *   - validateTokenScopes(): the top-level guard that checks MSAL result objects
 *     (both the .scopes array AND the embedded JWT) and raw token strings
 *   - Opaque token passthrough: personal Microsoft accounts return non-JWT
 *     tokens; the validator must not crash or reject them
 *   - Custom forbidden lists: accounts.json can override the default deny list
 *   - Case-insensitive matching: Microsoft may return "mail.readwrite.all"
 *
 * HOW TO DEBUG:
 *   Run in isolation:
 *     npx vitest run test/unit/security/token-validator.test.js
 *   If a test fails, check whether token-validator.js changed its forbidden-
 *   scope list (DEFAULT_FORBIDDEN_SCOPES) or its JWT decoding logic. The
 *   createFakeJwt() helper below builds real base64url tokens — inspect the
 *   decoded payload with: Buffer.from(parts[1], 'base64url').toString()
 *
 * RELATED FILES:
 *   src/node/security/token-validator.js — the module under test
 *   src/node/graph/client.js             — calls validateTokenScopes() on
 *                                          every token acquisition
 *   src/node/auth/msal-client.js         — acquires tokens; requests only
 *                                          safe scopes, but validator is the
 *                                          defense-in-depth safety net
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

// ── JWT Payload Decoder ──────────────────────────────────────────────────
// Tests for decodeJwtPayload() — the low-level base64url decoder that
// extracts the payload from a 3-part JWT. Must return null (not throw)
// for any input that isn't a well-formed JWT.

describe('JWT Payload Decoder', () => {
  // WHY: Baseline sanity — confirm we can round-trip a JWT payload through
  // base64url encode → decode and recover all standard claims (sub, name, scp).
  it('should decode a valid JWT payload', () => {
    const token = createFakeJwt({ sub: '123', name: 'Test User', scp: 'Mail.Read User.Read' });
    const payload = decodeJwtPayload(token);
    expect(payload.sub).toBe('123');
    expect(payload.name).toBe('Test User');
    expect(payload.scp).toBe('Mail.Read User.Read');
  });

  // WHY: Callers may pass non-string values (e.g., null from a failed MSAL
  // call, or undefined from a missing config field). Must return null, not throw.
  it('should return null for non-string input', () => {
    expect(decodeJwtPayload(null)).toBeNull();
    expect(decodeJwtPayload(undefined)).toBeNull();
    expect(decodeJwtPayload(123)).toBeNull();
  });

  // WHY: Empty string is a distinct edge case from null — it's a valid string
  // but not a valid JWT. Ensure we don't split('') and get garbage.
  it('should return null for empty string', () => {
    expect(decodeJwtPayload('')).toBeNull();
  });

  // WHY: Personal Microsoft accounts return opaque tokens (not JWTs). These
  // have fewer than 3 dot-separated parts. The decoder must return null so
  // checkScopes() can flag them as opaque and skip JWT-based validation.
  it('should return null for opaque tokens (non-JWT format)', () => {
    expect(decodeJwtPayload('only.two')).toBeNull();
    expect(decodeJwtPayload('no-dots')).toBeNull();
    expect(decodeJwtPayload('opaque-access-token-from-microsoft')).toBeNull();
  });
});

// ── Scope Checker (checkScopes) ──────────────────────────────────────────
// Tests for checkScopes() — returns a result object with { valid, forbidden,
// opaque, scopes }. Does NOT throw; callers inspect the result. This is the
// core matching engine that compares decoded JWT scopes against the forbidden
// list.

describe('Scope Checker', () => {
  // WHY: Happy path — a token carrying only delegated read scopes should pass
  // cleanly. Also verifies the returned scopes array contains the parsed values.
  it('should pass token with only safe scopes', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.ReadWrite Calendars.Read User.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
    expect(result.scopes).toContain('Mail.Read');
  });

  // WHY: Mail.Send was previously forbidden but is now explicitly ALLOWED.
  // This test guards against regressions that would re-block send capability.
  it('should allow token with Mail.Send (direct send)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send User.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  // WHY: Mail.Send.Shared enables delegate send-on-behalf-of. It must NOT be
  // confused with Mail.ReadWrite.All (which has ".All" suffix, not ".Shared").
  it('should allow token with Mail.Send.Shared (delegate send)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send.Shared' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  // WHY: THE critical security assertion. Mail.ReadWrite.All grants application-
  // level access to every mailbox in the tenant — this must ALWAYS be rejected.
  it('should reject token with Mail.ReadWrite.All', () => {
    const token = createFakeJwt({ scp: 'Mail.ReadWrite.All' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('Mail.ReadWrite.All');
  });

  // WHY: Custom forbidden lists can include multiple scopes. Verify that ALL
  // matches are reported in the result.forbidden array, not just the first one.
  it('should detect multiple forbidden scopes', () => {
    const token = createFakeJwt({ scp: 'Mail.ReadWrite.All Files.ReadWrite.All' });
    const result = checkScopes(token, ['Mail.ReadWrite.All', 'Files.ReadWrite.All']);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toHaveLength(2);
  });

  // WHY: An empty scp claim means no scopes were granted — this is valid (the
  // token just won't have access to anything). Must not false-positive.
  it('should handle empty scp claim', () => {
    const token = createFakeJwt({ scp: '' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  // WHY: Some JWTs (e.g., ID tokens or app-only tokens) have no scp claim at
  // all. The validator must treat "no scp" as "no forbidden scopes present".
  it('should handle missing scp claim', () => {
    const token = createFakeJwt({ sub: '123' });
    const result = checkScopes(token);
    expect(result.valid).toBe(true);
  });

  // WHY: Opaque tokens can't be decoded, so we can't inspect their scopes.
  // checkScopes() must return { valid: true, opaque: true } to signal that
  // scope validation should rely on the MSAL result's scopes array instead.
  it('should pass opaque (non-JWT) tokens', () => {
    const result = checkScopes('opaque-access-token');
    expect(result.valid).toBe(true);
    expect(result.opaque).toBe(true);
  });
});

// ── validateTokenScopes (top-level guard) ────────────────────────────────
// Tests for validateTokenScopes() — the public API called by GraphClient on
// every token acquisition. Unlike checkScopes(), this function THROWS on
// forbidden scopes. It accepts both raw token strings and MSAL result objects
// (with .scopes array + .accessToken), checking both paths as defense-in-depth.

describe('validateTokenScopes', () => {
  // WHY: Baseline — a normal JWT with only read scopes should pass without
  // throwing. If this fails, all Graph API calls in the app are broken.
  it('should not throw for safe JWT tokens', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Calendars.Read' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // WHY: Regression guard — Mail.Send was previously on the forbidden list.
  // After policy change, it must pass through validateTokenScopes without throw.
  it('should not throw for JWT tokens with Mail.Send (now allowed)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // WHY: Personal Microsoft accounts always return opaque tokens. If
  // validateTokenScopes crashes on these, personal account users are locked out.
  it('should not throw for opaque (non-JWT) tokens', () => {
    expect(() => validateTokenScopes('opaque-token')).not.toThrow();
  });

  // WHY: In production, GraphClient passes the full MSAL AuthenticationResult
  // object (not a raw string). Verify the object path works for safe scopes.
  it('should validate MSAL result objects with safe scopes', () => {
    const result = { scopes: ['Mail.Read', 'Calendars.Read'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  // WHY: Same Mail.Send regression guard, but through the MSAL result object
  // path. Both paths must agree that Mail.Send is allowed.
  it('should not throw for MSAL result objects with Mail.Send (now allowed)', () => {
    const result = { scopes: ['Mail.Read', 'Mail.Send'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  // WHY: Belt-and-suspenders defense — even if the MSAL .scopes array looks
  // clean, the actual JWT may contain forbidden scopes (e.g., if the AAD app
  // registration has admin-consented Mail.ReadWrite.All). Both must be checked.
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
