import { describe, it, expect } from 'vitest';
import { decodeJwtPayload, checkScopes, validateTokenScopes } from '../src/security/token-validator.js';

// Helper: create a fake JWT with given payload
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

  it('should reject token with Mail.Send', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send User.Read' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('Mail.Send');
  });

  it('should reject token with Mail.Send.Shared', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send.Shared' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('Mail.Send.Shared');
  });

  it('should reject token with Mail.ReadWrite.All', () => {
    const token = createFakeJwt({ scp: 'Mail.ReadWrite.All' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toContain('Mail.ReadWrite.All');
  });

  it('should detect multiple forbidden scopes', () => {
    const token = createFakeJwt({ scp: 'Mail.Send Mail.Send.Shared Mail.ReadWrite.All' });
    const result = checkScopes(token);
    expect(result.valid).toBe(false);
    expect(result.forbidden).toHaveLength(3);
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

  it('should throw for JWT tokens with Mail.Send', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    expect(() => validateTokenScopes(token)).toThrow('SECURITY');
    expect(() => validateTokenScopes(token)).toThrow('Mail.Send');
  });

  it('should not throw for opaque (non-JWT) tokens', () => {
    expect(() => validateTokenScopes('opaque-token')).not.toThrow();
  });

  it('should validate MSAL result objects with safe scopes', () => {
    const result = { scopes: ['Mail.Read', 'Calendars.Read'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).not.toThrow();
  });

  it('should throw for MSAL result objects with Mail.Send', () => {
    const result = { scopes: ['Mail.Read', 'Mail.Send'], accessToken: 'opaque-token' };
    expect(() => validateTokenScopes(result)).toThrow('SECURITY');
    expect(() => validateTokenScopes(result)).toThrow('Mail.Send');
  });

  it('should check both scopes array and JWT in MSAL result', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    const result = { scopes: ['Mail.Read'], accessToken: token };
    expect(() => validateTokenScopes(result)).toThrow('SECURITY');
  });
});
