import { describe, it, expect } from 'vitest';
import {
  resolvePermissions,
  validateRecipients,
  getForbiddenScopes,
  getAllowedScopes,
} from '../../../src/node/security/permissions.js';
import { validateTokenScopes } from '../../../src/node/security/token-validator.js';

// Helper: create a fake JWT with given payload
function createFakeJwt(payload) {
  const header = Buffer.from(JSON.stringify({ alg: 'RS256', typ: 'JWT' })).toString('base64url');
  const body = Buffer.from(JSON.stringify(payload)).toString('base64url');
  const signature = 'fake-signature';
  return `${header}.${body}.${signature}`;
}

describe('resolvePermissions', () => {
  it('should resolve with defaults only, no parent', () => {
    const data = {
      defaults: {
        permissions: {
          allowed: ['User.Read', 'Mail.Read'],
          forbidden: ['Mail.Send'],
          send_to: [],
        },
      },
      accounts: {
        work: {},
      },
    };

    const result = resolvePermissions('work', data);
    expect(result.allowed).toEqual(['User.Read', 'Mail.Read']);
    expect(result.forbidden).toEqual(['Mail.Send']);
    expect(result.send_to).toEqual([]);
  });

  it('should resolve parent chain (account inherits from parent which inherits from defaults)', () => {
    const data = {
      defaults: {
        permissions: {
          allowed: ['User.Read'],
          forbidden: ['Mail.Send', 'Mail.ReadWrite.All'],
          send_to: [],
        },
      },
      accounts: {
        base: {
          permissions: {
            allowed: ['+Mail.Read'],
          },
        },
        child: {
          parent: 'base',
          permissions: {
            allowed: ['+Calendars.Read'],
          },
        },
      },
    };

    const result = resolvePermissions('child', data);
    expect(result.allowed).toContain('User.Read');
    expect(result.allowed).toContain('Mail.Read');
    expect(result.allowed).toContain('Calendars.Read');
    expect(result.forbidden).toEqual(['Mail.Send', 'Mail.ReadWrite.All']);
  });

  it('should add scopes with + modifier', () => {
    const data = {
      defaults: {
        permissions: {
          allowed: ['User.Read'],
          forbidden: ['Mail.Send'],
          send_to: [],
        },
      },
      accounts: {
        work: {
          permissions: {
            allowed: ['+Mail.Read', '+Calendars.Read'],
          },
        },
      },
    };

    const result = resolvePermissions('work', data);
    expect(result.allowed).toEqual(['User.Read', 'Mail.Read', 'Calendars.Read']);
  });

  it('should remove scopes with - modifier on forbidden', () => {
    const data = {
      defaults: {
        permissions: {
          allowed: ['User.Read'],
          forbidden: ['Mail.Send', 'Mail.ReadWrite.All'],
          send_to: [],
        },
      },
      accounts: {
        trusted: {
          permissions: {
            forbidden: ['-Mail.Send'],
          },
        },
      },
    };

    const result = resolvePermissions('trusted', data);
    expect(result.forbidden).toEqual(['Mail.ReadWrite.All']);
    expect(result.forbidden).not.toContain('Mail.Send');
  });

  it('should detect circular parent references', () => {
    const data = {
      accounts: {
        a: { parent: 'b' },
        b: { parent: 'a' },
      },
    };

    expect(() => resolvePermissions('a', data)).toThrow(/[Cc]ircular/);
  });

  it('should work with no defaults block', () => {
    const data = {
      accounts: {
        work: {
          permissions: {
            allowed: ['User.Read'],
            forbidden: ['Mail.Send'],
          },
        },
      },
    };

    const result = resolvePermissions('work', data);
    expect(result.allowed).toEqual(['User.Read']);
    expect(result.forbidden).toEqual(['Mail.Send']);
    expect(result.send_to).toEqual([]);
  });

  it('should throw clear error if parent does not exist', () => {
    const data = {
      accounts: {
        child: { parent: 'nonexistent' },
      },
    };

    expect(() => resolvePermissions('child', data)).toThrow("Account 'nonexistent' not found");
  });

  it('should throw clear error if account does not exist', () => {
    const data = { accounts: {} };
    expect(() => resolvePermissions('missing', data)).toThrow("Account 'missing' not found");
  });

  it('should not duplicate scopes when + adds an already-present scope', () => {
    const data = {
      defaults: {
        permissions: {
          allowed: ['User.Read', 'Mail.Read'],
          forbidden: [],
          send_to: [],
        },
      },
      accounts: {
        work: {
          permissions: {
            allowed: ['+User.Read'],
          },
        },
      },
    };

    const result = resolvePermissions('work', data);
    expect(result.allowed.filter(s => s === 'User.Read')).toHaveLength(1);
  });
});

describe('send_to whitelist', () => {
  it('should allow all recipients when send_to is empty', () => {
    const perms = { send_to: [] };
    expect(validateRecipients(['anyone@example.com'], perms)).toBe(true);
  });

  it('should allow all recipients when send_to is undefined', () => {
    const perms = {};
    expect(validateRecipients(['anyone@example.com'], perms)).toBe(true);
  });

  it('should block unlisted addresses when send_to has entries', () => {
    const perms = { send_to: ['allowed@example.com'] };
    expect(() =>
      validateRecipients(['blocked@example.com'], perms)
    ).toThrow('not in send_to whitelist');
  });

  it('should allow whitelisted addresses', () => {
    const perms = { send_to: ['allowed@example.com'] };
    expect(validateRecipients(['allowed@example.com'], perms)).toBe(true);
  });

  it('should perform case-insensitive matching', () => {
    const perms = { send_to: ['User@Example.COM'] };
    expect(validateRecipients(['user@example.com'], perms)).toBe(true);
  });

  it('should list all blocked addresses in the error', () => {
    const perms = { send_to: ['ok@test.com'] };
    expect(() =>
      validateRecipients(['bad1@test.com', 'bad2@test.com'], perms)
    ).toThrow('bad1@test.com, bad2@test.com');
  });

  it('should union send_to across parent chain', () => {
    const data = {
      defaults: {
        permissions: {
          allowed: [],
          forbidden: [],
          send_to: ['default@example.com'],
        },
      },
      accounts: {
        parent: {
          permissions: {
            send_to: ['parent@example.com'],
          },
        },
        child: {
          parent: 'parent',
          permissions: {
            send_to: ['child@example.com'],
          },
        },
      },
    };

    const result = resolvePermissions('child', data);
    expect(result.send_to).toContain('default@example.com');
    expect(result.send_to).toContain('parent@example.com');
    expect(result.send_to).toContain('child@example.com');
  });
});

describe('getForbiddenScopes / getAllowedScopes', () => {
  it('should return forbidden scopes', () => {
    const perms = { forbidden: ['Mail.Send'], allowed: ['User.Read'] };
    expect(getForbiddenScopes(perms)).toEqual(['Mail.Send']);
  });

  it('should return allowed scopes', () => {
    const perms = { forbidden: ['Mail.Send'], allowed: ['User.Read'] };
    expect(getAllowedScopes(perms)).toEqual(['User.Read']);
  });

  it('should return empty arrays for undefined permissions', () => {
    expect(getForbiddenScopes(undefined)).toEqual([]);
    expect(getAllowedScopes(undefined)).toEqual([]);
  });
});

describe('token-validator backward compatibility', () => {
  it('should work without resolvedPermissions (default forbidden list)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    // Mail.Send is now allowed by default — only Mail.ReadWrite.All is forbidden
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  it('should work with custom forbidden list', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });
    // Custom list does NOT include Mail.Send → should pass
    expect(() => validateTokenScopes(token, ['Mail.ReadWrite.All'])).not.toThrow();
  });

  it('should use custom forbidden list for MSAL result objects', () => {
    const result = {
      scopes: ['Mail.Read', 'Mail.Send'],
      accessToken: createFakeJwt({ scp: 'Mail.Read Mail.Send' }),
    };
    // Custom list does NOT include Mail.Send → should pass
    expect(() => validateTokenScopes(result, ['Mail.ReadWrite.All'])).not.toThrow();
  });

  it('should reject with custom forbidden list when scope matches', () => {
    const token = createFakeJwt({ scp: 'Mail.Read CustomDanger' });
    expect(() => validateTokenScopes(token, ['CustomDanger'])).toThrow('SECURITY');
    expect(() => validateTokenScopes(token, ['CustomDanger'])).toThrow('CustomDanger');
  });
});
