/**
 * Write guard for read-only accounts.
 *
 * Read-only accounts are enforced at two layers:
 *   1. MSAL scopes — read-only accounts request only read scopes at login.
 *      Graph API returns HTTP 403 if a write operation is attempted.
 *   2. CLI command guard (THIS MODULE) — checks account mode before executing
 *      write commands. Provides a fast, clear error message instead of waiting
 *      for a 403 from Graph.
 *
 * Every CLI command that modifies data (send, draft, move, delete, flag,
 * mark-read, reply, forward, calendar create, calendar delete) should call
 * assertWriteAllowed() before making the API call.
 */

import { getAccountManager } from '../accounts/manager.js';

/**
 * Assert that the current account is allowed to perform write operations.
 * Throws with a clear error message if the account is read-only.
 *
 * @param {string} accountAlias - The account alias to check
 * @param {string} operation - Description of the blocked operation (for error message)
 * @throws {Error} If the account is read-only
 */
export function assertWriteAllowed(accountAlias, operation) {
  const manager = getAccountManager();
  if (manager.isReadOnly(accountAlias)) {
    console.error(`✗ Account "${accountAlias}" is read-only. Cannot ${operation}.`);
    console.error(`  To change this, run: outlook-cli account set ${accountAlias} --mode full`);
    process.exit(1);
  }
}
