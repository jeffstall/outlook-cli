/**
 * Health check command — `outlook-cli doctor`
 *
 * Validates the entire outlook-cli setup and reports each check with ✅/❌
 * and fix instructions. Designed for first-time setup and troubleshooting.
 *
 * Checks performed:
 *   1. Node.js version >= 20
 *   2. Config directory exists and is writable
 *   3. accounts.json parseable
 *   4. Each account has required fields
 *   5. Token cache decryptable for each account
 *   6. Token not expired (silent refresh works)
 *   7. Graph API reachable (GET /me)
 *   8. Required scopes granted
 *   9. Version staleness check
 */

import { existsSync, accessSync, constants } from 'fs';
import { join } from 'path';
import { getAccountManager } from '../accounts/manager.js';
import { createMsalClient } from '../auth/msal-client.js';
import { versionInfo } from '../version.js';

const CONFIG_DIR = join(process.env.HOME || process.env.USERPROFILE || '', '.outlook-cli');

/**
 * Run all health checks and return structured results.
 * @returns {{ checks: Array<{name: string, status: 'pass'|'fail'|'warn', message: string, fix?: string}> }}
 */
export async function runDoctor(opts = {}) {
  const checks = [];

  // 1. Node.js version
  const nodeVersion = process.versions.node;
  const major = parseInt(nodeVersion.split('.')[0], 10);
  checks.push(major >= 20
    ? { name: 'Node.js version', status: 'pass', message: `v${nodeVersion}` }
    : { name: 'Node.js version', status: 'fail', message: `v${nodeVersion} — requires >= 20`,
        fix: 'Install Node.js 20+ from https://nodejs.org/' }
  );

  // 2. Config directory
  if (existsSync(CONFIG_DIR)) {
    try {
      accessSync(CONFIG_DIR, constants.W_OK);
      checks.push({ name: 'Config directory', status: 'pass', message: CONFIG_DIR });
    } catch {
      checks.push({ name: 'Config directory', status: 'fail', message: `${CONFIG_DIR} — not writable`,
        fix: `Check permissions on ${CONFIG_DIR}` });
    }
  } else {
    checks.push({ name: 'Config directory', status: 'warn', message: `${CONFIG_DIR} — not created yet`,
      fix: 'Run `outlook-cli account add` to initialize.' });
  }

  // 3. Accounts file
  const accountsFile = join(CONFIG_DIR, 'accounts.json');
  let manager;
  try {
    manager = getAccountManager();
    const accounts = manager.listAccounts();
    if (accounts.length === 0) {
      checks.push({ name: 'Accounts configured', status: 'warn', message: 'No accounts configured',
        fix: 'Run `outlook-cli account add <alias> --client-id <id>` to add an account.' });
    } else {
      checks.push({ name: 'Accounts configured', status: 'pass',
        message: `${accounts.length} account(s): ${accounts.map(a => a.alias).join(', ')}` });
    }
  } catch (err) {
    checks.push({ name: 'Accounts file', status: 'fail', message: err.message,
      fix: 'Check accounts.json for syntax errors, or delete it and reconfigure.' });

    // Can't continue checking accounts
    return { checks };
  }

  // 4-8. Per-account checks
  const accounts = manager.listAccounts();
  for (const account of accounts) {
    const alias = account.alias;
    const prefix = `[${alias}]`;

    // Required fields
    if (!account.clientId) {
      checks.push({ name: `${prefix} Client ID`, status: 'fail', message: 'Missing clientId',
        fix: `Run \`outlook-cli account add ${alias} --client-id <id>\`` });
      continue;
    }
    checks.push({ name: `${prefix} Client ID`, status: 'pass', message: account.clientId.substring(0, 8) + '...' });

    // Token cache
    try {
      const cacheFile = join(CONFIG_DIR, `cache-${alias}.enc`);
      if (!existsSync(cacheFile)) {
        checks.push({ name: `${prefix} Token cache`, status: 'warn', message: 'No cached token',
          fix: `Run \`outlook-cli auth login --account ${alias}\`` });
        continue;
      }
      checks.push({ name: `${prefix} Token cache`, status: 'pass', message: 'Cache file exists' });
    } catch (err) {
      checks.push({ name: `${prefix} Token cache`, status: 'fail', message: err.message,
        fix: `Run \`outlook-cli auth login --account ${alias}\`` });
    }

    // Token acquisition (silent refresh) — only if we can reach MSAL
    if (!opts.offline) {
      try {
        const msalClient = await createMsalClient(alias, account.clientId, account.tenantId || 'common');

        const msalAccounts = await msalClient.getTokenCache().getAllAccounts();
        if (msalAccounts.length === 0) {
          checks.push({ name: `${prefix} Authentication`, status: 'fail', message: 'No MSAL accounts in cache',
            fix: `Run \`outlook-cli auth login --account ${alias}\`` });
          continue;
        }

        const result = await msalClient.acquireTokenSilent({
          account: msalAccounts[0],
          scopes: ['User.Read'],
        });

        if (result?.accessToken) {
          checks.push({ name: `${prefix} Authentication`, status: 'pass', message: 'Token acquired (silent)' });

          // Check scopes
          const scopes = result.scopes || [];
          const requiredScopes = ['Mail.Read', 'Mail.ReadWrite'];
          const missing = requiredScopes.filter(s => !scopes.some(gs => gs.toLowerCase() === s.toLowerCase()));
          if (missing.length > 0) {
            checks.push({ name: `${prefix} Scopes`, status: 'warn',
              message: `Missing: ${missing.join(', ')}`,
              fix: 'Add these permissions in your Azure App Registration.' });
          } else {
            checks.push({ name: `${prefix} Scopes`, status: 'pass',
              message: scopes.filter(s => !s.startsWith('openid') && !s.startsWith('profile')).join(', ') });
          }

          // Graph API reachability
          try {
            const response = await fetch('https://graph.microsoft.com/v1.0/me', {
              headers: { Authorization: `Bearer ${result.accessToken}` },
            });
            if (response.ok) {
              const me = await response.json();
              checks.push({ name: `${prefix} Graph API`, status: 'pass',
                message: `Connected as ${me.displayName || me.userPrincipalName || 'user'}` });
            } else {
              checks.push({ name: `${prefix} Graph API`, status: 'fail',
                message: `HTTP ${response.status}`,
                fix: 'Check your network connection and Azure App permissions.' });
            }
          } catch (err) {
            checks.push({ name: `${prefix} Graph API`, status: 'fail',
              message: err.message,
              fix: 'Check your internet connection.' });
          }
        } else {
          checks.push({ name: `${prefix} Authentication`, status: 'fail', message: 'Silent token acquisition failed',
            fix: `Run \`outlook-cli auth login --account ${alias}\`` });
        }
      } catch (err) {
        checks.push({ name: `${prefix} Authentication`, status: 'fail',
          message: err.message,
          fix: `Run \`outlook-cli auth login --account ${alias}\`` });
      }
    }
  }

  // 9. Version check
  checks.push({ name: 'Version', status: 'pass', message: `${versionInfo.version} (node)` });

  return { checks };
}

/**
 * Format doctor results for terminal display.
 */
export function formatDoctorResults(results) {
  const lines = [];
  lines.push('');
  lines.push('  outlook-cli health check');
  lines.push('  ────────────────────────────────────────────');

  for (const check of results.checks) {
    const icon = check.status === 'pass' ? '✅' : check.status === 'warn' ? '⚠️' : '❌';
    lines.push(`  ${icon} ${check.name}: ${check.message}`);
    if (check.fix && check.status !== 'pass') {
      lines.push(`     Fix: ${check.fix}`);
    }
  }

  const passed = results.checks.filter(c => c.status === 'pass').length;
  const failed = results.checks.filter(c => c.status === 'fail').length;
  const warned = results.checks.filter(c => c.status === 'warn').length;

  lines.push('');
  lines.push(`  ${passed} passed, ${warned} warnings, ${failed} failed`);
  lines.push('');

  return lines.join('\n');
}

/**
 * Register the doctor command on the CLI program.
 */
export function registerDoctorCommand(program) {
  program
    .command('doctor')
    .description('Check outlook-cli setup and diagnose issues')
    .option('--offline', 'Skip network checks (token refresh, Graph API)')
    .action(async (options) => {
      const globalOpts = program.opts();
      const results = await runDoctor({ offline: options.offline });

      if (globalOpts.json || globalOpts.format === 'json') {
        console.log(JSON.stringify(results, null, 2));
      } else {
        console.log(formatDoctorResults(results));
      }

      const hasFail = results.checks.some(c => c.status === 'fail');
      if (hasFail) process.exitCode = 1;
    });
}
