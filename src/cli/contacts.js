import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as contactsApi from '../graph/contacts.js';
import { formatContactList, formatOutput } from '../output/formatter.js';

export function registerContactsCommands(program) {
  const contacts = new Command('contacts').description('Contact search');

  contacts
    .command('search <query>')
    .description('Search contacts and global address list')
    .option('--top <n>', 'number of results', '25')
    .action(async (query, options) => {
      const globalOpts = program.opts();
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account);

      const results = await contactsApi.searchContacts(client, query, { top: parseInt(options.top) });

      if (globalOpts.json) {
        formatOutput(results, { json: true });
      } else {
        formatContactList(results);
      }
    });

  program.addCommand(contacts);
}
