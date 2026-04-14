/**
 * CLI program setup — central wiring of all subcommands and global options.
 *
 * Global options defined here are available to every subcommand via `program.opts()`.
 * Each subcommand module (auth, mail, etc.) registers itself on the program instance.
 *
 * Option resolution order (in each subcommand):
 *   1. CLI flags (highest priority)
 *   2. JSON input file (--input)
 *   3. Account defaults (~/.outlook-cli/accounts.json)
 *   4. Environment variables (OUTLOOK_CLI_*)
 */
import { Command } from 'commander';
import { createRequire } from 'module';
import { registerAuthCommands } from './auth.js';
import { registerAccountCommands } from './account.js';
import { registerMailCommands } from './mail.js';
import { registerCalendarCommands } from './calendar.js';
import { registerContactsCommands } from './contacts.js';
import { registerWatchCommands } from './watch.js';
import { stampVersion } from '../version.js';

const require = createRequire(import.meta.url);
const versionInfo = require('../../shared/version.json');

export function createProgram() {
  const program = new Command();

  program
    .name('outlook-cli')
    .description('Cross-platform CLI for Microsoft Outlook via Graph API')
    .version(`${versionInfo.version} (node)`)
    // --account selects which authenticated account to use (each has its own token cache)
    .option('-a, --account <alias>', 'use specific account (default: default account)')
    // --as enables delegate access: Graph API calls target /users/{email} instead of /me
    .option('--as <email>', 'access another user\'s mailbox as delegate')
    .option('--format <type>', 'output format: text, json, markdown, html (default: text)')
    .option('--json', 'shorthand for --format json')
    .option('--output <file>', 'write output to file instead of stdout')
    .option('--verbose', 'verbose logging');

  // Registration order doesn't matter — Commander dispatches by command name.
  // Grouped logically: auth/account first (setup), then data commands.
  registerAuthCommands(program);
  registerAccountCommands(program);
  registerMailCommands(program);
  registerCalendarCommands(program);
  registerContactsCommands(program);
  registerWatchCommands(program);

  return program;
}
