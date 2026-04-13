import { Command } from 'commander';
import { registerAuthCommands } from './auth.js';
import { registerAccountCommands } from './account.js';
import { registerMailCommands } from './mail.js';
import { registerCalendarCommands } from './calendar.js';
import { registerContactsCommands } from './contacts.js';

export function createProgram() {
  const program = new Command();

  program
    .name('outlook-cli')
    .description('Cross-platform CLI for Microsoft Outlook via Graph API')
    .version('1.0.0')
    .option('--account <alias>', 'use specific account (default: default account)')
    .option('--as <email>', 'access another user\'s mailbox as delegate')
    .option('--format <type>', 'output format: text, json, markdown, html (default: text)')
    .option('--json', 'shorthand for --format json')
    .option('--output <file>', 'write output to file instead of stdout')
    .option('--verbose', 'verbose logging');

  registerAuthCommands(program);
  registerAccountCommands(program);
  registerMailCommands(program);
  registerCalendarCommands(program);
  registerContactsCommands(program);

  return program;
}
