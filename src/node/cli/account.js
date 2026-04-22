/**
 * Account CLI commands — multi-account management (add, remove, list, set-default).
 *
 * ACCOUNT ADD FLOW:
 *   1. User provides alias + client ID (Azure app registration)
 *   2. Account is saved with placeholder email "(not yet authenticated)"
 *   3. User must then run `outlook-cli auth login --account <alias>` to authenticate
 *
 * This two-step flow (add then login) keeps account registration separate from authentication,
 * so accounts can be pre-configured in scripts before interactive login happens.
 *
 * CLIENT ID SOURCE: --client-id flag > OUTLOOK_CLI_CLIENT_ID env var. The client
 * ID is the Azure AD App Registration's Application (client) ID. Each account
 * may use a different app registration.
 */

import { Command } from 'commander';
import { getAccountManager } from '../accounts/manager.js';
import { formatOutput } from '../output/formatter.js';

export function registerAccountCommands(program) {
  const account = new Command('account').description('Multi-account management');

  /**
   * Add: Registers an account alias with its Azure app client ID and tenant.
   * Does NOT authenticate — that's a separate `auth login` step.
   *
   * --read-only: Restricts the account to read-only operations. The CLI will
   * request only read scopes at login and block write commands (send, draft, etc.).
   *
   * --scopes: Custom MSAL scopes for advanced permission tiers. Overrides both
   * the default full-access scopes and the --read-only preset.
   */
  account
    .command('add <alias>')
    .description('Add a new account')
    .option('--client-id <id>', 'Azure app client ID')
    .option('--tenant <id>', 'Azure AD tenant ID (default: "common")')
    .option('--read-only', 'restrict to read-only mode (no send, draft, move, delete)')
    .option('--scopes <list>', 'custom MSAL scopes (comma-separated, advanced)')
    .option('--provider <type>', 'backend provider: "graph" (default) or "bridge"')
    .option('--bridge-url <url>', 'COM Bridge server URL (only for provider: bridge)')
    .option('--bridge-secret <secret>', 'shared secret for bridge authentication')
    .option('--bridge-account <name>', 'bridge account name for multi-store routing')
    .action(async (alias, options) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const clientId = options.clientId || process.env.OUTLOOK_CLI_CLIENT_ID;
      const provider = options.provider || null;
      const isBridge = provider === 'bridge';

      // Validate provider value if specified
      if (provider && provider !== 'graph' && provider !== 'bridge') {
        console.error(`Error: Unknown provider "${provider}". Valid providers: "graph", "bridge".`);
        process.exit(1);
      }

      // Bridge provider requires a bridge URL but not a client ID.
      // Graph provider requires a client ID but not a bridge URL.
      if (isBridge) {
        if (!options.bridgeUrl) {
          console.error('Error: --bridge-url is required when --provider is "bridge".');
          process.exit(1);
        }
      } else {
        if (options.bridgeUrl || options.bridgeSecret) {
          console.error('Error: --bridge-url and --bridge-secret are only valid with --provider bridge.');
          process.exit(1);
        }
        if (!clientId) {
          console.error('Error: --client-id is required (or set OUTLOOK_CLI_CLIENT_ID env var)');
          process.exit(1);
        }
      }

      const accountInfo = {
        // WHY null for bridge: bridge accounts discover email from the health endpoint.
        // Setting a placeholder like "(not yet authenticated)" would display incorrectly.
        email: isBridge ? null : '(not yet authenticated)',
        tenantId: options.tenant || 'common',
        clientId: clientId || '',
        mode: options.readOnly ? 'read-only' : 'full',
      };

      if (provider) accountInfo.provider = provider;
      if (options.bridgeUrl) accountInfo.bridgeUrl = options.bridgeUrl;
      if (options.bridgeSecret) accountInfo.bridgeSecret = options.bridgeSecret;
      if (options.bridgeAccount) accountInfo.bridgeAccount = options.bridgeAccount;

      // Custom scopes override the mode preset
      if (options.scopes) {
        accountInfo.scopes = options.scopes.split(',').map(s => s.trim());
      }

      manager.upsertAccount(alias, accountInfo);

      const modeLabel = options.readOnly ? ' (read-only)' : '';
      if (globalOpts.json) {
        formatOutput({
          success: true, alias, clientId: clientId || '',
          tenantId: options.tenant || 'common',
          mode: accountInfo.mode,
          provider: provider || 'graph',
          scopes: accountInfo.scopes,
        }, { json: true });
      } else if (isBridge) {
        console.log(`✓ Account "${alias}" added${modeLabel} (provider: bridge → ${options.bridgeUrl}).`);
      } else {
        console.log(`✓ Account "${alias}" added${modeLabel}. Run \`outlook-cli auth login --account ${alias}\` to authenticate.`);
      }
    });

  account
    .command('remove <alias>')
    .description('Remove an account')
    .action((alias) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();

      if (!manager.getAccount(alias)) {
        console.error(`Account "${alias}" not found.`);
        process.exit(1);
      }

      manager.removeAccount(alias);

      if (globalOpts.json) {
        formatOutput({ success: true, removed: alias }, { json: true });
      } else {
        console.log(`✓ Account "${alias}" removed.`);
      }
    });

  account
    .command('rename <old-alias> <new-alias>')
    .description('Rename an account alias')
    .action((oldAlias, newAlias) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();

      if (!manager.getAccount(oldAlias)) {
        console.error(`Account "${oldAlias}" not found.`);
        process.exit(1);
      }

      if (manager.getAccount(newAlias)) {
        console.error(`Account "${newAlias}" already exists.`);
        process.exit(1);
      }

      manager.renameAccount(oldAlias, newAlias);

      if (globalOpts.json) {
        formatOutput({ success: true, oldAlias, newAlias }, { json: true });
      } else {
        console.log(`✓ Account "${oldAlias}" renamed to "${newAlias}".`);
      }
    });

  account
    .command('list')
    .description('List all accounts')
    .action(async () => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const accounts = manager.listAccounts();
      const defaultAlias = manager.getDefaultAlias();

      if (globalOpts.json) {
        // WHY dictionary (not array): allows direct access like accounts.test.email
        // without searching through an array. The internal data model is already a dict.
        formatOutput({ accounts: manager.data.accounts, defaultAccount: defaultAlias }, { json: true });
      } else {
        if (accounts.length === 0) {
          console.log('No accounts configured. Run `outlook-cli account add <alias> --client-id <id>` to add one.');
          return;
        }

        // WHY table format: the old format didn't show bridge account emails or
        // make the provider/health status clear at a glance. A columnar layout
        // lets users quickly see alias, email, and connection status.

        // First pass: resolve bridge health + email so we can compute column widths.
        const rows = [];
        for (const acct of accounts) {
          const marker = acct.alias === defaultAlias ? '*' : ' ';
          const modeTag = acct.mode === 'read-only' ? ' [ro]' : '';
          const alias = acct.alias + modeTag;

          if (acct.provider === 'bridge') {
            let bridgeStatus = 'offline';
            let email = null;
            if (acct.bridgeUrl) {
              try {
                const healthUrl = acct.bridgeUrl.replace(/\/+$/, '') + '/health';
                const controller = new AbortController();
                const timeout = setTimeout(() => controller.abort(), 2000);
                const resp = await fetch(healthUrl, { signal: controller.signal });
                clearTimeout(timeout);
                if (resp.ok) {
                  bridgeStatus = '✓ healthy';

                  // WHY parse health JSON: the bridge returns the Outlook user's email
                  // in the health response so we can display it without separate auth.
                  const json = await resp.json();
                  if (json.email) email = json.email;

                  // WHY cache email: so it displays correctly even when bridge is offline.
                  if (email && email !== acct.email) {
                    manager.upsertAccount(acct.alias, { email });
                  }
                } else {
                  bridgeStatus = `error (${resp.status})`;
                }
              } catch {
                bridgeStatus = 'offline';
              }
            }
            const accountTag = acct.bridgeAccount ? ` → ${acct.bridgeAccount}` : '';

            // WHY show host:port (not full URL): keeps the provider column compact.
            let hostPort = '';
            if (acct.bridgeUrl) {
              try { const u = new URL(acct.bridgeUrl); hostPort = u.host; } catch { hostPort = acct.bridgeUrl; }
            }

            // WHY fallback chain: live email → cached email → "(bridge)"
            // WHY filter placeholder: legacy bridge accounts stored "(not yet authenticated)"
            const cachedEmail = acct.email === '(not yet authenticated)' ? null : acct.email;
            const displayEmail = email || cachedEmail || '(bridge)';
            rows.push({ marker, alias, email: displayEmail, provider: `bridge: ${bridgeStatus} (${hostPort}${accountTag})` });
          } else {
            const email = acct.email || '(not yet authenticated)';
            rows.push({ marker, alias, email, provider: 'M365' });
          }
        }

        // Compute column widths
        const aliasWidth = Math.max(5, ...rows.map(r => r.alias.length));
        const emailWidth = Math.max(5, ...rows.map(r => r.email.length));

        // Print table
        console.log(`  ${'Alias'.padEnd(aliasWidth)}   ${'Email'.padEnd(emailWidth)}   Provider`);
        console.log(`  ${'─'.repeat(aliasWidth)}   ${'─'.repeat(emailWidth)}   ${'─'.repeat(40)}`);
        for (const { marker, alias, email, provider } of rows) {
          console.log(`${marker} ${alias.padEnd(aliasWidth)}   ${email.padEnd(emailWidth)}   ${provider}`);
        }
      }
    });

  account
    .command('set-default <alias>')
    .description('Set the default account')
    .action((alias) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();

      if (!manager.getAccount(alias)) {
        console.error(`Account "${alias}" not found.`);
        process.exit(1);
      }

      manager.setDefault(alias);

      if (globalOpts.json) {
        formatOutput({ success: true, defaultAccount: alias }, { json: true });
      } else {
        console.log(`✓ Default account set to "${alias}".`);
      }
    });

  /**
   * Set: Modify an existing account's settings (mode, scopes, tenant, client-id).
   * Changes to mode or scopes require re-login to take effect.
   */
  account
    .command('set <alias>')
    .description('Update account settings')
    .option('--read-only', 'restrict to read-only mode')
    .option('--mode <mode>', 'account mode: "full" or "read-only"')
    .option('--scopes <list>', 'custom MSAL scopes (comma-separated)')
    .option('--client-id <id>', 'change Azure app client ID')
    .option('--tenant <id>', 'change Azure AD tenant ID')
    .option('--provider <type>', 'backend provider: "graph" or "bridge"')
    .option('--bridge-url <url>', 'COM Bridge server URL')
    .option('--bridge-secret <secret>', 'shared secret for bridge authentication')
    .option('--bridge-account <name>', 'bridge account name for multi-store routing')
    .action((alias, options) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();

      if (!manager.getAccount(alias)) {
        console.error(`Account "${alias}" not found.`);
        process.exit(1);
      }

      // Validate provider value if specified
      if (options.provider && options.provider !== 'graph' && options.provider !== 'bridge') {
        console.error(`Error: Unknown provider "${options.provider}". Valid providers: "graph", "bridge".`);
        process.exit(1);
      }

      const updates = {};
      const needsRelogin = [];

      if (options.readOnly) {
        updates.mode = 'read-only';
        needsRelogin.push('mode');
      } else if (options.mode) {
        if (!['full', 'read-only'].includes(options.mode)) {
          console.error('Error: --mode must be "full" or "read-only"');
          process.exit(1);
        }
        updates.mode = options.mode;
        needsRelogin.push('mode');
      }

      if (options.scopes) {
        updates.scopes = options.scopes.split(',').map(s => s.trim());
        needsRelogin.push('scopes');
      }

      if (options.clientId) {
        updates.clientId = options.clientId;
        needsRelogin.push('client-id');
      }

      if (options.tenant) {
        updates.tenantId = options.tenant;
        needsRelogin.push('tenant');
      }

      if (options.provider) {
        updates.provider = options.provider;
      }

      if (options.bridgeUrl) {
        updates.bridgeUrl = options.bridgeUrl;
      }

      if (options.bridgeSecret) {
        updates.bridgeSecret = options.bridgeSecret;
      }

      if (options.bridgeAccount) {
        updates.bridgeAccount = options.bridgeAccount;
      }

      if (Object.keys(updates).length === 0) {
        console.error('Error: No settings to update. Use --read-only, --mode, --scopes, --client-id, --tenant, --provider, --bridge-url, --bridge-secret, or --bridge-account.');
        process.exit(1);
      }

      manager.upsertAccount(alias, updates);

      if (globalOpts.json) {
        formatOutput({ success: true, alias, updated: Object.keys(updates), needsRelogin: needsRelogin.length > 0 }, { json: true });
      } else {
        console.log(`✓ Account "${alias}" updated.`);
        if (needsRelogin.length > 0) {
          console.log(`  Note: Re-login required for changes to take effect.`);
          console.log(`  Run: outlook-cli auth login --account ${alias}`);
        }
      }
    });

  program.addCommand(account);
}
