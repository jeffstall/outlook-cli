/**
 * PURPOSE:  Verify the configurable permission system that controls which Microsoft Graph API
 *           scopes each account can request (allowed/forbidden), hierarchical config inheritance
 *           (defaults → parent → child with +/- modifiers), send_to recipient whitelists, and
 *           integration with token-validator.js.
 *
 * WHAT:     Tests resolvePermissions() chain resolution, mergeWithModifiers() +/- semantics,
 *           validateRecipients() whitelist enforcement, getForbiddenScopes/getAllowedScopes
 *           accessors, and validateTokenScopes() backward-compat paths.
 *
 * SECURITY: Mail.ReadWrite.All is the critical forbidden scope — it grants application-level
 *           access to ALL mailboxes. Mail.Send and Mail.Send.Shared are allowed (own-account
 *           send). These tests ensure the permission system correctly enforces these boundaries
 *           through configuration, not just hardcoded lists.
 *
 * HOW-TO-DEBUG:
 *   npx vitest run test/unit/security/permissions.test.js
 *   - Chain resolution bugs: check mergeWithModifiers() in permissions.js for +/- prefix
 *     handling and the isDefaults flag that strips modifiers at the base level.
 *   - Circular parent errors: trace resolveRecursive() visited-set logic.
 *   - Token validation failures: check DEFAULT_FORBIDDEN_SCOPES in token-validator.js and
 *     findForbiddenScopes() case-insensitive comparison.
 *
 * RELATED FILES:
 *   src/node/security/permissions.js    — resolvePermissions, validateRecipients, accessors
 *   src/node/security/token-validator.js — validateTokenScopes, checkScopes, decodeJwtPayload
 *   test/unit/security/crypto.test.js   — companion security test (encryption layer)
 */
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

// ── resolvePermissions: hierarchical config resolution ────────────────────────────────────────
describe('resolvePermissions', () => {
  // WHY: The simplest path — an account with no parent and no overrides must inherit exactly
  // the defaults block. Catches regressions where defaults are skipped or send_to is not
  // initialized to [].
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

  // WHY: Three-level chain (defaults → base → child) is the core inheritance model. Each
  // level's + modifiers must accumulate without losing earlier scopes. Forbidden scopes must
  // pass through unchanged when no -modifier is applied.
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

  // WHY: The + modifier is the primary mechanism for child accounts to extend the defaults
  // without replacing the entire list. Verifies that +Mail.Read and +Calendars.Read are
  // appended after User.Read, preserving order.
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

  // WHY: Trusted accounts may need Mail.Send removed from the forbidden list. The - modifier
  // on forbidden is security-sensitive — it LOOSENS restrictions, so it must work precisely:
  // only the named scope is removed, others remain. Here Mail.ReadWrite.All must survive while
  // Mail.Send is removed.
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

  // WHY: Circular parent chains (a→b→a) would cause infinite recursion in resolveRecursive().
  // The visited-set detection must throw before stack overflow. This is a misconfiguration
  // guard, not a security boundary.
  it('should detect circular parent references', () => {
    const data = {
      accounts: {
        a: { parent: 'b' },
        b: { parent: 'a' },
      },
    };

    expect(() => resolvePermissions('a', data)).toThrow(/[Cc]ircular/);
  });

  // WHY: accounts.json may omit the defaults block entirely (e.g., minimal single-account
  // setup). The resolver must not crash on missing defaults and must still initialize send_to
  // to [] so validateRecipients() works.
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

  // WHY: A typo in the parent field (e.g., "parent": "nonexistnt") must produce an actionable
  // error message naming the missing account, not a cryptic undefined-access crash deep in the
  // resolver.
  it('should throw clear error if parent does not exist', () => {
    const data = {
      accounts: {
        child: { parent: 'nonexistent' },
      },
    };

    expect(() => resolvePermissions('child', data)).toThrow("Account 'nonexistent' not found");
  });

  // WHY: Resolving a completely unknown account alias must fail early with a message that names
  // the missing alias, guiding the user to check accounts.json.
  it('should throw clear error if account does not exist', () => {
    const data = { accounts: {} };
    expect(() => resolvePermissions('missing', data)).toThrow("Account 'missing' not found");
  });

  // WHY: If defaults already includes User.Read and a child does +User.Read, the resolved list
  // must not contain User.Read twice. Duplicates would cause confusing MSAL scope requests and
  // break equality assertions elsewhere.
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

// ── send_to whitelist: per-account recipient restrictions ───────────────────────────────────────
describe('send_to whitelist', () => {
  // WHY: An empty send_to list means "no restrictions" — any recipient is allowed. This is the
  // default for accounts that don't configure send_to and must not accidentally block mail
  // sends.
  it('should allow all recipients when send_to is empty', () => {
    const perms = { send_to: [] };
    expect(validateRecipients(['anyone@example.com'], perms)).toBe(true);
  });

  // WHY: When accounts.json omits send_to entirely (undefined), it must behave identically to
  // empty — no restrictions. Guards against undefined?.length crashes in validateRecipients().
  it('should allow all recipients when send_to is undefined', () => {
    const perms = {};
    expect(validateRecipients(['anyone@example.com'], perms)).toBe(true);
  });

  // WHY: The core security gate — once send_to has entries, ANY unlisted address must be
  // blocked with a descriptive error. This prevents accidental sends to unauthorized recipients
  // from restricted accounts.
  it('should block unlisted addresses when send_to has entries', () => {
    const perms = { send_to: ['allowed@example.com'] };
    expect(() =>
      validateRecipients(['blocked@example.com'], perms)
    ).toThrow('not in send_to whitelist');
  });

  // WHY: Positive path — whitelisted addresses must pass validation. Without this, we'd only
  // know the blocking works but not the allow path.
  it('should allow whitelisted addresses', () => {
    const perms = { send_to: ['allowed@example.com'] };
    expect(validateRecipients(['allowed@example.com'], perms)).toBe(true);
  });

  // WHY: Email addresses are case-insensitive per RFC 5321. A whitelist entry of
  // "User@Example.COM" must match "user@example.com" — otherwise users get blocked by trivial
  // casing differences in the To: field.
  it('should perform case-insensitive matching', () => {
    const perms = { send_to: ['User@Example.COM'] };
    expect(validateRecipients(['user@example.com'], perms)).toBe(true);
  });

  // WHY: When multiple recipients are blocked, the error must list ALL of them so the user can
  // fix the entire recipient list in one pass instead of getting one error at a time.
  it('should list all blocked addresses in the error', () => {
    const perms = { send_to: ['ok@test.com'] };
    expect(() =>
      validateRecipients(['bad1@test.com', 'bad2@test.com'], perms)
    ).toThrow('bad1@test.com, bad2@test.com');
  });

  // WHY: send_to uses union semantics across the parent chain — children can ADD recipients but
  // never remove parent-level entries. This ensures a child account can't silently bypass a
  // parent's recipient restrictions.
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

// ── getForbiddenScopes / getAllowedScopes: permission accessors ───────────────────────────────
describe('getForbiddenScopes / getAllowedScopes', () => {
  // WHY: Basic accessor contract — getForbiddenScopes returns the forbidden array from resolved
  // permissions, used by token-validator to build its custom forbidden list.
  it('should return forbidden scopes', () => {
    const perms = { forbidden: ['Mail.Send'], allowed: ['User.Read'] };
    expect(getForbiddenScopes(perms)).toEqual(['Mail.Send']);
  });

  // WHY: Symmetric accessor — getAllowedScopes returns the allowed array, used by MSAL scope
  // requests to know which scopes to request.
  it('should return allowed scopes', () => {
    const perms = { forbidden: ['Mail.Send'], allowed: ['User.Read'] };
    expect(getAllowedScopes(perms)).toEqual(['User.Read']);
  });

  // WHY: When called before permissions are resolved (e.g., during initial login before
  // accounts.json exists), these accessors receive undefined. They must return [] rather than
  // crashing, so callers can safely spread or iterate the result.
  it('should return empty arrays for undefined permissions', () => {
    expect(getForbiddenScopes(undefined)).toEqual([]);
    expect(getAllowedScopes(undefined)).toEqual([]);
  });
});

// ── token-validator backward compatibility ───────────────────────────────────────────────────────
// These tests verify that validateTokenScopes() works with both the old call signature (raw
// JWT string, no custom list) and the new signature (raw JWT or MSAL result object, optional
// custom forbidden list from the configurable permission system).
describe('token-validator backward compatibility', () => {
  // WHY: Before the configurable permission system, validateTokenScopes() was called with just
  // a raw JWT. It must still work without a forbiddenList argument, falling back to
  // DEFAULT_FORBIDDEN_SCOPES (only Mail.ReadWrite.All). Mail.Send is allowed by default, so
  // this token must pass.
  it('should work without resolvedPermissions (default forbidden list)', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });

    // Mail.Send is now allowed by default — only Mail.ReadWrite.All is forbidden
    expect(() => validateTokenScopes(token)).not.toThrow();
  });

  // WHY: With a custom forbidden list, only scopes IN that list should trigger rejection.
  // Mail.Send is present in the token but NOT in the custom list ['Mail.ReadWrite.All'], so
  // this must pass — proving the custom list overrides the default behavior, not supplements
  // it.
  it('should work with custom forbidden list', () => {
    const token = createFakeJwt({ scp: 'Mail.Read Mail.Send' });

    // Custom list does NOT include Mail.Send → should pass
    expect(() => validateTokenScopes(token, ['Mail.ReadWrite.All'])).not.toThrow();
  });

  // WHY: MSAL result objects (with .scopes array + .accessToken) are the primary input in
  // production. The validator checks BOTH the scopes array AND the decoded JWT claims
  // (belt-and-suspenders). This test ensures the custom forbidden list flows through both code
  // paths for MSAL objects.
  it('should use custom forbidden list for MSAL result objects', () => {
    const result = {
      scopes: ['Mail.Read', 'Mail.Send'],
      accessToken: createFakeJwt({ scp: 'Mail.Read Mail.Send' }),
    };

    // Custom list does NOT include Mail.Send → should pass
    expect(() => validateTokenScopes(result, ['Mail.ReadWrite.All'])).not.toThrow();
  });

  // WHY: The rejection path — when a token contains a scope that IS in the custom forbidden
  // list, the error must include both "SECURITY" (for log alerting) and the specific scope name
  // (for diagnosis). Two assertions verify both parts of the error message independently.
  it('should reject with custom forbidden list when scope matches', () => {
    const token = createFakeJwt({ scp: 'Mail.Read CustomDanger' });
    expect(() => validateTokenScopes(token, ['CustomDanger'])).toThrow('SECURITY');
    expect(() => validateTokenScopes(token, ['CustomDanger'])).toThrow('CustomDanger');
  });
});
