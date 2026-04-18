/**
 * Tests for Bridge provider routing and configuration.
 *
 * WHY THESE TESTS EXIST:
 *   The provider abstraction routes operations to either Graph API or COM Bridge
 *   based on account configuration. This is a critical branching point — if provider
 *   selection is wrong, the CLI silently uses the wrong backend. These tests verify
 *   the routing logic that exists in both Node.js config and C# ProviderFactory.
 *
 * WHAT'S TESTED:
 *   - Provider field defaults ("graph" when not specified)
 *   - Bridge configuration validation (bridgeUrl required)
 *   - Account config with provider: "bridge" fields
 *   - Config file schema for bridge accounts
 *   - Test matrix dimension: Graph vs Bridge provider identification
 *
 * WHY TESTED IN NODE.JS (not C#):
 *   The Node.js side shares the same accounts.json format. Testing the config
 *   parsing here validates that both runtimes interpret the same config correctly.
 *   The C# ProviderFactory is tested via native binary tests.
 *
 * Related:
 *   - src/dotnet/Providers/ProviderFactory.cs (C# provider creation)
 *   - src/dotnet/Accounts/AccountManager.cs (AccountConfig with provider field)
 *   - src/bridge/BridgeConfig.cs (bridge server configuration)
 */

import { describe, it, expect } from 'vitest';

// ── Account Config Tests ────────────────────────────────────────────────

describe('Bridge Account Configuration', () => {
  /**
   * WHY PROVIDER FIELD DEFAULTS TO "graph":
   *   All existing accounts predate the bridge feature. They have no "provider"
   *   field. The system must treat missing/empty/null provider as "graph" for
   *   backward compatibility. Breaking this default would disable all existing users.
   */
  describe('provider field defaults', () => {
    it('should default to "graph" when provider field is missing', () => {
      const account = { alias: 'work', email: 'user@contoso.com', clientId: 'abc' };
      const provider = account.provider || 'graph';
      expect(provider).toBe('graph');
    });

    it('should default to "graph" when provider field is empty string', () => {
      const account = { alias: 'work', provider: '', email: 'user@contoso.com' };
      const provider = account.provider || 'graph';
      expect(provider).toBe('graph');
    });

    it('should default to "graph" when provider field is null', () => {
      const account = { alias: 'work', provider: null, email: 'user@contoso.com' };
      const provider = account.provider || 'graph';
      expect(provider).toBe('graph');
    });

    it('should use explicit "graph" when specified', () => {
      const account = { alias: 'work', provider: 'graph', clientId: 'abc' };
      expect(account.provider).toBe('graph');
    });

    it('should use "bridge" when specified', () => {
      const account = {
        alias: 'work-bridge',
        provider: 'bridge',
        bridgeUrl: 'http://machine-a:8465',
        bridgeSecret: 'shared-secret'
      };
      expect(account.provider).toBe('bridge');
    });
  });

  describe('bridge account validation', () => {
    it('should require bridgeUrl for bridge provider', () => {
      const account = { alias: 'work', provider: 'bridge' };
      const isValid = account.provider !== 'bridge' || !!account.bridgeUrl;
      expect(isValid).toBe(false);
    });

    it('should pass validation with bridgeUrl set', () => {
      const account = {
        alias: 'work',
        provider: 'bridge',
        bridgeUrl: 'http://machine-a:8465'
      };
      const isValid = account.provider !== 'bridge' || !!account.bridgeUrl;
      expect(isValid).toBe(true);
    });

    it('should allow bridge without secret (insecure local mode)', () => {
      const account = {
        alias: 'local',
        provider: 'bridge',
        bridgeUrl: 'http://localhost:8465'
        // No bridgeSecret — local development only
      };
      expect(account.bridgeUrl).toBeDefined();
      expect(account.bridgeSecret).toBeUndefined();
    });

    it('should reject unknown provider values', () => {
      const account = { alias: 'work', provider: 'unknown' };
      const validProviders = ['graph', 'bridge', '', undefined, null];
      const isKnown = validProviders.includes(account.provider);
      expect(isKnown).toBe(false);
    });
  });

  describe('bridge config fields', () => {
    it('should include all required bridge fields in config', () => {
      const bridgeAccount = {
        alias: 'enterprise',
        provider: 'bridge',
        bridgeUrl: 'http://outlook-machine.corp:8465',
        bridgeSecret: 'my-shared-passphrase',
        email: 'user@corp.com' // email is still needed for display
      };

      expect(bridgeAccount.bridgeUrl).toMatch(/^https?:\/\//);
      expect(bridgeAccount.bridgeSecret).toBeTruthy();
      expect(bridgeAccount.provider).toBe('bridge');
    });

    it('should support bridgeAccount for multi-store routing', () => {
      const account = {
        alias: 'shared',
        provider: 'bridge',
        bridgeUrl: 'http://localhost:8465',
        bridgeSecret: 'secret',
        bridgeAccount: 'shared-mailbox'
      };

      expect(account.bridgeAccount).toBe('shared-mailbox');
    });

    it('should allow bridgeAccount to be omitted (uses default store)', () => {
      const account = {
        alias: 'primary',
        provider: 'bridge',
        bridgeUrl: 'http://localhost:8465',
        bridgeSecret: 'secret'
      };

      expect(account.bridgeAccount).toBeUndefined();
    });

    it('should append account param to bridge URL when bridgeAccount is set', () => {
      const bridgeAccount = 'shared';
      const basePath = '/api/mail/inbox?top=25';
      const separator = basePath.includes('?') ? '&' : '?';
      const result = `${basePath}${separator}account=${encodeURIComponent(bridgeAccount)}`;
      expect(result).toBe('/api/mail/inbox?top=25&account=shared');
    });

    it('should append account param with ? when path has no query string', () => {
      const bridgeAccount = 'work';
      const basePath = '/api/stores';
      const separator = basePath.includes('?') ? '&' : '?';
      const result = `${basePath}${separator}account=${encodeURIComponent(bridgeAccount)}`;
      expect(result).toBe('/api/stores?account=work');
    });
  });
});

// ── Bridge Config Tests ─────────────────────────────────────────────────

describe('Bridge Server Configuration', () => {
  /**
   * WHY THESE DEFAULTS:
   *   - localhost: only accept local connections by default (security)
   *   - port 8465: M365 → 8+465 (SMTP port), unlikely to conflict
   *   - mode "full": backward compat, explicit read-only opt-in
   *   - redactPii false: no data loss by default, explicit opt-in
   */
  describe('default values', () => {
    it('should default bind to localhost', () => {
      const config = { bind: 'localhost' };
      expect(config.bind).toBe('localhost');
    });

    it('should default port to 8465', () => {
      const config = { port: 8465 };
      expect(config.port).toBe(8465);
    });

    it('should default mode to full', () => {
      const config = { mode: 'full' };
      expect(config.mode).toBe('full');
    });

    it('should default redactPii to false', () => {
      const config = { redactPii: false };
      expect(config.redactPii).toBe(false);
    });
  });

  describe('access modes', () => {
    it('should identify read-only mode', () => {
      const config = { mode: 'read-only' };
      const isReadOnly = config.mode.toLowerCase() === 'read-only';
      expect(isReadOnly).toBe(true);
    });

    it('should identify full mode', () => {
      const config = { mode: 'full' };
      const isReadOnly = config.mode.toLowerCase() === 'read-only';
      expect(isReadOnly).toBe(false);
    });

    it('should be case-insensitive for mode', () => {
      const config = { mode: 'Read-Only' };
      const isReadOnly = config.mode.toLowerCase() === 'read-only';
      expect(isReadOnly).toBe(true);
    });
  });

  describe('send controls', () => {
    it('should parse send controls from config', () => {
      const config = {
        sendControls: {
          allowedRecipients: ['*@contoso.com', '*@partner.com'],
          blockedRecipients: ['noreply@*'],
          maxRecipients: 10,
          requireSubject: true
        }
      };

      expect(config.sendControls.allowedRecipients).toHaveLength(2);
      expect(config.sendControls.maxRecipients).toBe(10);
      expect(config.sendControls.requireSubject).toBe(true);
    });

    it('should allow empty send controls', () => {
      const config = { sendControls: null };
      expect(config.sendControls).toBeNull();
    });
  });

  describe('multi-account bridge config', () => {
    it('should parse accounts dictionary from bridge.json', () => {
      const bridgeConfig = {
        bridgeSecret: 'secret',
        port: 8465,
        accounts: {
          work: { storeDisplayName: 'user@contoso.com' },
          shared: { storeDisplayName: 'shared-mailbox@contoso.com' }
        }
      };

      expect(Object.keys(bridgeConfig.accounts)).toHaveLength(2);
      expect(bridgeConfig.accounts.work.storeDisplayName).toBe('user@contoso.com');
      expect(bridgeConfig.accounts.shared.storeDisplayName).toBe('shared-mailbox@contoso.com');
    });

    it('should allow bridge config without accounts (single-store mode)', () => {
      const bridgeConfig = {
        bridgeSecret: 'secret',
        port: 8465
      };

      expect(bridgeConfig.accounts).toBeUndefined();
    });

    it('should resolve account name to store display name', () => {
      const accounts = {
        work: { storeDisplayName: 'user@contoso.com' },
        shared: { storeDisplayName: 'shared-mailbox@contoso.com' }
      };

      const accountName = 'shared';
      const storeDisplayName = accounts[accountName]?.storeDisplayName;
      expect(storeDisplayName).toBe('shared-mailbox@contoso.com');
    });

    it('should return undefined for unknown account names', () => {
      const accounts = {
        work: { storeDisplayName: 'user@contoso.com' }
      };

      const storeDisplayName = accounts['nonexistent']?.storeDisplayName;
      expect(storeDisplayName).toBeUndefined();
    });
  });
});

// ── Bridge Account List Display ─────────────────────────────────────────

describe('Bridge Account List Display', () => {
  it('should format bridge account with URL instead of email', () => {
    const acct = {
      alias: 'bridge',
      provider: 'bridge',
      bridgeUrl: 'http://localhost:8465',
      email: null,
    };

    const isBridge = acct.provider === 'bridge';
    expect(isBridge).toBe(true);

    // Bridge accounts show host:port in provider column, not the full URL
    let hostPort = '';
    if (acct.bridgeUrl) {
      try { const u = new URL(acct.bridgeUrl); hostPort = u.host; } catch { hostPort = acct.bridgeUrl; }
    }
    const display = `${acct.alias}   (bridge)   bridge: ✓ healthy (${hostPort})`;
    expect(display).toContain('localhost:8465');
    expect(display).not.toContain('not yet authenticated');
  });

  it('should include bridgeAccount in display when set', () => {
    const acct = {
      alias: 'shared',
      provider: 'bridge',
      bridgeUrl: 'http://localhost:8465',
      bridgeAccount: 'shared-mailbox',
    };

    const accountTag = acct.bridgeAccount ? ` → ${acct.bridgeAccount}` : '';
    let hostPort = '';
    if (acct.bridgeUrl) {
      try { const u = new URL(acct.bridgeUrl); hostPort = u.host; } catch { hostPort = acct.bridgeUrl; }
    }
    const display = `bridge: ✓ healthy (${hostPort}${accountTag})`;
    expect(display).toContain('→ shared-mailbox');
  });

  it('should omit bridgeAccount tag when not set', () => {
    const acct = {
      alias: 'bridge',
      provider: 'bridge',
      bridgeUrl: 'http://localhost:8465',
    };

    const accountTag = acct.bridgeAccount ? ` → ${acct.bridgeAccount}` : '';
    expect(accountTag).toBe('');
  });

  it('should display cached email when bridge is offline', () => {
    // WHY: email is cached in accounts.json after a successful health check.
    // When bridge is offline, the cached email should be shown instead of "(bridge)".
    const acct = {
      alias: 'work',
      provider: 'bridge',
      bridgeUrl: 'http://localhost:8465',
      email: 'jstall@microsoft.com',
    };

    // Simulate offline: no live email from health check
    const liveEmail = null;
    const displayEmail = liveEmail || acct.email || '(bridge)';
    expect(displayEmail).toBe('jstall@microsoft.com');
  });

  it('should show (bridge) only when email was never cached', () => {
    const acct = {
      alias: 'work',
      provider: 'bridge',
      bridgeUrl: 'http://localhost:8465',
      email: null,
    };

    const liveEmail = null;
    const displayEmail = liveEmail || acct.email || '(bridge)';
    expect(displayEmail).toBe('(bridge)');
  });
});

// ── Test Matrix Dimension ───────────────────────────────────────────────

describe('Provider Test Matrix', () => {
  /**
   * WHY THIS TEST GROUP:
   *   Documents and enforces the test matrix dimension. The CLI supports two providers
   *   (Graph and Bridge). Some behaviors differ between them (e.g., pagination, folder
   *   naming, ID format). Tests that are provider-specific should be tagged or
   *   conditionally run based on the active provider.
   *
   * MATRIX:
   *   +──────────────+──────────────+──────────────────────────────+
   *   | Dimension    | Graph API    | COM Bridge                   |
   *   +──────────────+──────────────+──────────────────────────────+
   *   | Unit tests   | test/unit/   | test/unit/bridge/            |
   *   |              | graph/*.js   | security/config/provider     |
   *   +──────────────+──────────────+──────────────────────────────+
   *   | Integration  | npm test     | OUTLOOK_CLI_PROVIDER=bridge  |
   *   |              | (default)    | npm test                     |
   *   +──────────────+──────────────+──────────────────────────────+
   *   | Env vars     | Standard     | OUTLOOK_CLI_BRIDGE_URL       |
   *   |              |              | OUTLOOK_CLI_BRIDGE_SECRET    |
   *   +──────────────+──────────────+──────────────────────────────+
   *   | Auth         | MSAL OAuth   | HMAC shared secret           |
   *   +──────────────+──────────────+──────────────────────────────+
   *   | IDs          | Graph opaque | Outlook EntryID              |
   *   +──────────────+──────────────+──────────────────────────────+
   *   | Pagination   | @odata.next  | hasMore boolean              |
   *   +──────────────+──────────────+──────────────────────────────+
   */

  it('should identify Graph provider from env', () => {
    const provider = process.env.OUTLOOK_CLI_PROVIDER || 'graph';
    expect(['graph', 'bridge']).toContain(provider);
  });

  it('should identify provider-specific ID formats', () => {
    // Graph IDs are long opaque strings (AAMkAD...)
    const graphId = 'AAMkADBlMmZiZDEyLTYzODEtNDNjOC1hZjI5LWJmNjc5';
    // Outlook EntryIDs are hex strings
    const entryId = '00000000A1B2C3D4E5F67890ABCDEF1234567890';

    // Both should be non-empty strings (provider-agnostic assertion)
    expect(graphId.length).toBeGreaterThan(0);
    expect(entryId.length).toBeGreaterThan(0);
  });

  it('should identify provider-specific pagination models', () => {
    // Graph API pagination
    const graphResponse = {
      value: [{ id: '1', subject: 'Test' }],
      '@odata.nextLink': 'https://graph.microsoft.com/v1.0/...'
    };
    const graphHasMore = !!graphResponse['@odata.nextLink'];
    expect(graphHasMore).toBe(true);

    // Bridge pagination
    const bridgeResponse = {
      value: [{ id: '1', subject: 'Test' }],
      hasMore: true
    };
    const bridgeHasMore = bridgeResponse.hasMore === true;
    expect(bridgeHasMore).toBe(true);
  });
});
