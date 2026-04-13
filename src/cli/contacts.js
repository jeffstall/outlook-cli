/**
 * Contacts CLI commands — search and alias management.
 *
 * COMMAND STRUCTURE:
 *   contacts search <query>     — Search Graph API (personal contacts + People/GAL)
 *   contacts alias set <n> <e>  — Create/update a local alias shortcut
 *   contacts alias remove <n>   — Remove a local alias
 *   contacts alias list         — List all local aliases
 *
 * The "alias" subcommand is a nested Commander command group (Command within Command).
 * Aliases are purely local (stored in ~/.outlook-cli/aliases.json) — they never
 * touch the Graph API. The search command is the only one that calls Graph.
 *
 * DELEGATE ACCESS: Search supports --as for delegate access, same as mail/calendar.
 */

import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import * as contactsApi from '../graph/contacts.js';
import { output } from '../output/render.js';
import { loadInput, mergeInput } from '../input.js';
import { setAlias, removeAlias, listAliases, resolveAlias } from '../contacts/aliases.js';

/**
 * Build a Graph API client — same delegate-aware pattern as mail.js/calendar.js.
 */
async function buildClient(globalOpts) {
  const delegateFor = globalOpts.as ? resolveAlias(globalOpts.as) : undefined;
  const { account, alias } = await resolveAccount(globalOpts.account);
  return createGraphClient(alias, account, { delegateFor });
}

export function registerContactsCommands(program) {
  const contacts = new Command('contacts').description('Contacts and aliases');

  /**
   * Search: Queries Graph API for contacts across personal contacts and People API.
   * Results are merged and deduplicated by graph/contacts.js.
   */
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

      const client = await buildClient(globalOpts);
      const results = await contactsApi.searchContacts(client, q, { top: parseInt(opts.top || '25') });

      await output(results, 'contactList', globalOpts);
    });

  // ── Alias subcommands ───────────────────────────────
  // Aliases are a nested command group — a Commander "Command" added to "contacts".
  // These are purely local operations (no Graph API calls, no auth required).

  const alias = new Command('alias').description('Manage contact aliases (local shortcuts for email addresses)');

  alias
    .command('set <name> <email>')
    .description('Create or update an alias (e.g. "fred" → "freddie@outlook.com")')
    .action(async (name, email) => {
      const globalOpts = program.opts();
      try {
        const result = setAlias(name, email);
        await output(result, 'generic', globalOpts);
        if (!globalOpts.json && !globalOpts.format) {
          console.log(`✓ Alias "${result.name}" → ${result.email}`);
        }
      } catch (err) {
        console.error(`Error: ${err.message}`);
        process.exit(1);
      }
    });

  alias
    .command('remove <name>')
    .description('Remove an alias')
    .action(async (name) => {
      const globalOpts = program.opts();
      try {
        const result = removeAlias(name);
        await output(result, 'generic', globalOpts);
        if (!globalOpts.json && !globalOpts.format) {
          console.log(`✓ Alias "${result.name}" removed (was → ${result.email})`);
        }
      } catch (err) {
        console.error(`Error: ${err.message}`);
        process.exit(1);
      }
    });

  alias
    .command('list')
    .description('List all aliases')
    .action(async () => {
      const globalOpts = program.opts();
      const aliases = listAliases();
      await output(aliases, 'aliasList', globalOpts);
      if (!globalOpts.json && !globalOpts.format) {
        if (aliases.length === 0) {
          console.log('No aliases configured. Add one with: outlook-cli contacts alias set fred freddie@outlook.com');
        } else {
          console.log('\nAliases:');
          for (const a of aliases) {
            console.log(`  ${a.name} → ${a.email}`);
          }
        }
      }
    });

  contacts.addCommand(alias);
  program.addCommand(contacts);
}
