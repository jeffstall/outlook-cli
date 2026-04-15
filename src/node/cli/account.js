/**
 * Account CLI commands — multi-account management (add, remove, list, set-default).
 *
 * ACCOUNT ADD FLOW:
 *   1. User provides alias + client ID (Azure app registration)
 *   2. Account is saved with placeholder email "(not yet authenticated)"
 *   3. User must then run `outlook-cli auth login --account <alias>` to authenticate
 *
 * This two-step flow (add then login) keeps account registration separate from
 * authentication, so accounts can be pre-configured in scripts before interactive
 * login happens.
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
    .action(async (alias, options) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const clientId = options.clientId || process.env.OUTLOOK_CLI_CLIENT_ID;

      if (!clientId) {
        console.error('Error: --client-id is required (or set OUTLOOK_CLI_CLIENT_ID env var)');
        process.exit(1);
      }

      const accountInfo = {
        email: '(not yet authenticated)',
        tenantId: options.tenant || 'common',
        clientId,
        mode: options.readOnly ? 'read-only' : 'full',
      };

      // Custom scopes override the mode preset
      if (options.scopes) {
        accountInfo.scopes = options.scopes.split(',').map(s => s.trim());
      }

      manager.upsertAccount(alias, accountInfo);

      const modeLabel = options.readOnly ? ' (read-only)' : '';
      if (globalOpts.json) {
        formatOutput({
          success: true, alias, clientId,
          tenantId: options.tenant || 'common',
          mode: accountInfo.mode,
          scopes: accountInfo.scopes,
        }, { json: true });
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
    .command('list')
    .description('List all accounts')
    .action(() => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const accounts = manager.listAccounts();
      const defaultAlias = manager.getDefaultAlias();

      if (globalOpts.json) {
        formatOutput({ accounts, defaultAccount: defaultAlias }, { json: true });
      } else {
        if (accounts.length === 0) {
          console.log('No accounts configured. Run `outlook-cli account add <alias> --client-id <id>` to add one.');
          return;
        }
        console.log('Accounts:');
        for (const acct of accounts) {
          const marker = acct.alias === defaultAlias ? ' (default)' : '';
          const modeTag = acct.mode === 'read-only' ? ' [read-only]' : '';
          console.log(`  ${acct.alias}${marker}${modeTag} — ${acct.email} [${acct.tenantId}]`);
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
    .action((alias, options) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();

      if (!manager.getAccount(alias)) {
        console.error(`Account "${alias}" not found.`);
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

      if (Object.keys(updates).length === 0) {
        console.error('Error: No settings to update. Use --read-only, --mode, --scopes, --client-id, or --tenant.');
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
