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

  it('should reject non-string input', () => {
    expect(() => decodeJwtPayload(null)).toThrow('Invalid token');
    expect(() => decodeJwtPayload(undefined)).toThrow('Invalid token');
    expect(() => decodeJwtPayload(123)).toThrow('Invalid token');
  });

  it('should reject empty string', () => {
    expect(() => decodeJwtPayload('')).toThrow('Invalid token');
  });

  it('should reject malformed JWT (wrong number of parts)', () => {
    expect(() => decodeJwtPayload('only.two')).toThrow('Invalid JWT format');
    expect(() => decodeJwtPayload('no-dots')).toThrow('Invalid JWT format');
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
});

describe('validateTokenScopes', () => {
  it('should not throw for safe tokens', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Calendars.Read' });
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  it('should throw for tokens with Mail.Send', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    expect(() => validateTokenScopes(token)).toThrow('SECURITY');
    expect(() => validateTokenScopes(token)).toThrow('Mail.Send');
  });
});
