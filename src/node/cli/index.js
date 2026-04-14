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
import { registerDoctorCommand } from './doctor.js';
import { registerUpgradeCommand, runStartupMigration } from './upgrade.js';
import { registerLogCommands } from './log.js';
import { stampVersion } from '../version.js';
import { OutlookCliError, formatError, formatErrorJson } from '../errors.js';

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
  registerDoctorCommand(program);
  registerUpgradeCommand(program);
  registerLogCommands(program);

  // G1: Run startup migration before any command executes.
  // This ensures config files and database are at current schema.
  program.hook('preAction', (thisCommand) => {
    // Skip migration check for the upgrade command itself (it does its own checks)
    const commandName = thisCommand.args?.[0] || thisCommand.name?.();
    if (commandName === 'upgrade') return;

    try {
      const verbose = thisCommand.opts?.()?.verbose || false;
      const { messages, errors } = runStartupMigration({ verbose });

      for (const msg of messages) {
        console.error(`ℹ️  ${msg}`);
      }
      for (const err of errors) {
        console.error(`⚠️  ${err}`);
      }
    } catch (error) {
      // G3: Breaking change detected — show actionable error and exit
      handleCommandError(error, thisCommand);
      process.exit(process.exitCode || 2);
    }
  });

  // Install global error handler on all commands
  installGlobalErrorHandler(program);

  return program;
}

/**
 * Wrap every command's action handler with error handling.
 * Catches OutlookCliError (formatted with fix instructions) and
 * generic errors (formatted with stack trace in verbose mode).
 */
function installGlobalErrorHandler(program) {
  function wrapCommand(cmd) {
    const listeners = cmd.listeners('command:*');
    
    // Wrap the action handler if one exists
    const originalAction = cmd._actionHandler;
    if (originalAction) {
      cmd._actionHandler = async (...args) => {
        try {
          return await originalAction.apply(cmd, args);
        } catch (error) {
          handleCommandError(error, cmd);
        }
      };
    }

    // Recursively wrap subcommands
    for (const sub of cmd.commands) {
      wrapCommand(sub);
    }
  }

  wrapCommand(program);
}

/**
 * Handle a command error — format and print to stderr, set exit code.
 */
function handleCommandError(error, cmd) {
  const globalOpts = cmd.optsWithGlobals?.() || cmd.opts?.() || {};
  const verbose = globalOpts.verbose || false;
  const isJson = globalOpts.json || globalOpts.format === 'json';

  if (isJson) {
    console.error(JSON.stringify(formatErrorJson(error), null, 2));
  } else {
    console.error(formatError(error, { verbose }));
  }

  process.exitCode = error instanceof OutlookCliError ? 1 : 2;
}

