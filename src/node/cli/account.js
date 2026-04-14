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
   */
  account
    .command('add <alias>')
    .description('Add a new account')
    .option('--client-id <id>', 'Azure app client ID')
    .option('--tenant <id>', 'Azure AD tenant ID (default: "common")')
    .action(async (alias, options) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const clientId = options.clientId || process.env.OUTLOOK_CLI_CLIENT_ID;

      if (!clientId) {
        console.error('Error: --client-id is required (or set OUTLOOK_CLI_CLIENT_ID env var)');
        process.exit(1);
      }

      manager.upsertAccount(alias, {
        email: '(not yet authenticated)',
        tenantId: options.tenant || 'common',
        clientId,
      });

      if (globalOpts.json) {
        formatOutput({ success: true, alias, clientId, tenantId: options.tenant || 'common' }, { json: true });
      } else {
        console.log(`✓ Account "${alias}" added. Run \`outlook-cli auth login --account ${alias}\` to authenticate.`);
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
          console.log(`  ${acct.alias}${marker} — ${acct.email} [${acct.tenantId}]`);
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

  program.addCommand(account);
}
