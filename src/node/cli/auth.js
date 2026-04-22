/**
 * Auth CLI commands — login, logout, and status.
 *
 * FLOW SELECTION: Two auth flows are supported:
 *   1. Interactive (default) — opens a browser for OAuth2 authorization code flow.
 *      Best for local development and desktop use.
 *   2. Device Code (--device-code) — displays a code for the user to enter at
 *      https://microsoft.com/devicelogin. Required for headless/SSH environments
 *      where a browser can't be opened.
 *
 * AUTHORITY AUTO-RETRY: When using device code flow, the MSAL pre-flight check
 * may detect that the tenant ID is wrong (e.g., user specified "common" but the
 * app is single-tenant). If auth-flows.js throws an error with a `correctTenant`
 * property, we automatically rebuild the MSAL client with the correct tenant and
 * retry. This avoids a confusing error message for the user.
 *
 * SECURITY: After login, validateTokenScopes checks that the acquired token does
 * NOT include Mail.Send — we want that scope only when explicitly sending.
 */

import { Command } from 'commander';
import { getAccountManager } from '../accounts/manager.js';
import { createMsalClient, getScopes } from '../auth/msal-client.js';
import { interactiveLogin, deviceCodeLogin } from '../auth/auth-flows.js';
import { validateTokenScopes } from '../security/token-validator.js';
import { formatOutput } from '../output/formatter.js';
import { output } from '../output/render.js';

export function registerAuthCommands(program) {
  const auth = new Command('auth').description('Authentication management');

  auth
    .command('login')
    .description('Authenticate with Microsoft (default account)')
    .option('--device-code', 'use device code flow (for headless environments)')
    .option('--tenant <id>', 'Azure AD tenant ID (default: "common")')
    .option('--client-id <id>', 'Azure app client ID')
    .action(async (options) => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const accountAlias = globalOpts.account || manager.getDefaultAlias() || 'default';

      try {
        let account = manager.getAccount(accountAlias);

        // Resolve tenant with fallback chain: CLI flag > saved account > default
        let tenantId = options.tenant || account?.tenantId || 'common';
        const clientId = options.clientId || account?.clientId || process.env.OUTLOOK_CLI_CLIENT_ID;

        if (!clientId) {
          console.error('Error: No client ID configured.');
          console.error('Provide --client-id, set OUTLOOK_CLI_CLIENT_ID env var, or add an account first.');
          process.exitCode = 1;
          return;
        }

        let msalClient = await createMsalClient(accountAlias, clientId, tenantId);

        // Resolve per-account scopes: custom scopes > read-only preset > global defaults
        const accountMode = account?.mode;
        const customScopes = account?.scopes;
        const loginScopes = getScopes({ customScopes, mode: accountMode });

        let result;
        if (options.deviceCode) {
          try {
            result = await deviceCodeLogin(msalClient, { verbose: globalOpts.verbose, scopes: loginScopes });
          } catch (retryErr) {
            // AUTHORITY AUTO-RETRY: If pre-flight detected a tenant mismatch,
            // rebuild the MSAL client with the correct tenant and retry once.
            // This handles the common case where "common" doesn't work for
            // single-tenant app registrations.
            if (retryErr.correctTenant) {
              tenantId = retryErr.correctTenant;
              msalClient = await createMsalClient(accountAlias, clientId, tenantId);
              result = await deviceCodeLogin(msalClient, { verbose: globalOpts.verbose, scopes: loginScopes });
            } else {
              throw retryErr;
            }
          }
        } else {
          // Interactive flow — opens system browser for OAuth2 authorization
          result = await interactiveLogin(msalClient, { scopes: loginScopes });
        }

        // Validate that the login token doesn't have dangerous scopes (Mail.Send)
        validateTokenScopes(result);

        // Persist account metadata so future commands can look up clientId/tenantId
        manager.upsertAccount(accountAlias, {
          email: result.account?.username || 'unknown',
          tenantId,
          clientId,
          homeAccountId: result.account?.homeAccountId,
        });

        if (globalOpts.json) {
          formatOutput({ success: true, account: accountAlias, email: result.account?.username }, { json: true });
        } else {
          console.log(`✓ Logged in as ${result.account?.username || 'unknown'} (account: ${accountAlias})`);
        }
      } catch (err) {
        // Provide user-friendly error messages for common Azure AD errors.
        // Each AADSTS code maps to a specific misconfiguration scenario.
        const msg = err.message || String(err);
        if (msg.includes('invalid_grant')) {
          console.error('Login failed: The device code expired or was already used.');
          console.error('Please try again — you have ~15 minutes to enter the code after it appears.');
        } else if (msg.includes('authorization_pending')) {
          console.error('Login timed out waiting for you to enter the code.');
        } else if (msg.includes('AADSTS700016') || msg.includes('not found in the directory')) {
          console.error('Login failed: The client ID was not found in Microsoft Entra ID.');
          console.error('Verify your --client-id matches the Application (client) ID in your App Registration.');
        } else if (msg.includes('AADSTS65001') || msg.includes('consent')) {
          console.error('Login failed: Admin consent may be required for the requested permissions.');
        } else {
          console.error(`Login failed: ${msg}`);
        }
        if (globalOpts.verbose) console.error(err);

        // Use exitCode instead of process.exit() to let pending async handles
        // (e.g., MSAL HTTP requests, token cache writes) close cleanly before
        // the Node.js process exits. process.exit() would terminate immediately.
        process.exitCode = 1;
      }
    });

  /**
   * Logout: Clears ALL cached tokens for the account by iterating through
   * the MSAL cache. This ensures both access and refresh tokens are removed.
   */
  auth
    .command('logout')
    .description('Clear cached tokens for the current account')
    .action(async () => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const accountAlias = globalOpts.account || manager.getDefaultAlias() || 'default';

      try {
        const account = manager.getAccount(accountAlias);
        if (!account) {
          console.error(`No account found with alias: ${accountAlias}`);
          process.exitCode = 1;
          return;
        }

        const msalClient = await createMsalClient(accountAlias, account.clientId, account.tenantId);
        const cache = msalClient.getTokenCache();
        const accounts = await cache.getAllAccounts();

        for (const acct of accounts) {
          await cache.removeAccount(acct);
        }

        if (globalOpts.json) {
          formatOutput({ success: true, account: accountAlias }, { json: true });
        } else {
          console.log(`✓ Logged out of account: ${accountAlias}`);
        }
      } catch (err) {
        console.error(`Logout failed: ${err.message}`);
        process.exitCode = 1;
      }
    });

  /**
   * Status: Checks if valid cached tokens exist without attempting to refresh.
   * Reports the account alias, email, and tenant — useful for scripted health checks.
   */
  auth
    .command('status')
    .description('Show authentication status')
    .action(async () => {
      const globalOpts = program.opts();
      const manager = getAccountManager();
      const accountAlias = globalOpts.account || manager.getDefaultAlias() || 'default';

      try {
        const account = manager.getAccount(accountAlias);
        if (!account) {
          if (globalOpts.json) {
            formatOutput({ authenticated: false, account: accountAlias }, { json: true });
          } else {
            console.log(`Account "${accountAlias}" not configured.`);
          }
          return;
        }

        const msalClient = await createMsalClient(accountAlias, account.clientId, account.tenantId);
        const cache = msalClient.getTokenCache();
        const accounts = await cache.getAllAccounts();

        const status = {
          account: accountAlias,
          email: account.email,
          authenticated: accounts.length > 0,
          tenantId: account.tenantId,
        };

        if (globalOpts.json) {
          formatOutput(status, { json: true });
        } else {
          console.log(`Account:       ${accountAlias}`);
          console.log(`Email:         ${account.email}`);
          console.log(`Authenticated: ${accounts.length > 0 ? '✓ yes' : '✗ no'}`);
          console.log(`Tenant:        ${account.tenantId}`);
        }
      } catch (err) {
        console.error(`Status check failed: ${err.message}`);
        process.exitCode = 1;
      }
    });

  program.addCommand(auth);
}
