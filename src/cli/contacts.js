import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as contactsApi from '../graph/contacts.js';
import { formatContactList, formatOutput } from '../output/formatter.js';
import { loadInput, mergeInput } from '../input.js';

export function registerContactsCommands(program) {
  const contacts = new Command('contacts').description('Contact search');

  contacts
    .command('search [query]')
    .description('Search contacts and global address list')
    .option('--input <file>', 'load options from JSON file (use "-" for stdin)')
    .option('--top <n>', 'number of results')
    .action(async (query, options) => {
      const globalOpts = program.opts();
      const jsonInput = await loadInput(options.input);
      const opts = mergeInput(jsonInput, { top: options.top });
      const q = query || opts.query;

      if (!q) {
        console.error('Error: query is required (positional arg or "query" in --input JSON)');
        process.exit(1);
      }

      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);
      const results = await contactsApi.searchContacts(client, q, { top: parseInt(opts.top || '25') });

      if (globalOpts.json) {
        formatOutput(results, { json: true });
      } else {
        formatContactList(results);
      }
    });

  program.addCommand(contacts);
}
