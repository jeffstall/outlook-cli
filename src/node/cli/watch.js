/**
 * CLI command: `outlook-cli watch`
 *
 * Runs a long-lived process that monitors mail and calendar for changes
 * using Microsoft Graph delta queries. Emits events to stdout as they occur.
 *
 * USE CASES:
 *   1. OpenClaw/NanoClaw agents: pipe stdout in JSONL mode to react to new emails
 *      outlook-cli watch --jsonl | agent-process
 *
 *   2. Human monitoring: run in a terminal to see real-time notifications
 *      outlook-cli watch --interval 60
 *
 *   3. Selective watching: only mail, only calendar, specific folder
 *      outlook-cli watch --no-calendar --folder "Important"
 *
 * HOW IT WORKS:
 *   - First sync: establishes baseline (no events emitted for existing items)
 *   - Subsequent syncs: emits events only for NEW changes (added/modified/deleted)
 *   - Delta tokens persisted to disk so restarts pick up where they left off
 *   - Ctrl+C for graceful shutdown (completes current sync, saves state)
 *
 * AGENT INTEGRATION:
 *   In JSONL mode, each line is a self-contained JSON object:
 *   {"type":"mail.changed","timestamp":"2024-...","data":{"subject":"...",...}}
 *
 *   Event types:
 *   - mail.changed    — new or modified email
 *   - mail.removed    — deleted email
 *   - calendar.changed — new or modified calendar event
 *   - calendar.removed — deleted calendar event
 *   - sync.status     — informational (initial sync, errors)
 *   - heartbeat       — periodic liveness signal
 */

import { Command } from 'commander';
import { resolveAccount } from '../accounts/manager.js';
import { createGraphClient } from '../graph/client.js';
import { resolveAlias } from '../contacts/aliases.js';
import { startWatcher } from '../watch/watcher.js';

export function registerWatchCommands(program) {
  program
    .command('watch')
    .description('Watch for mail and calendar changes in real-time (delta sync)')
    .option('--interval <seconds>', 'poll interval in seconds (min: 30, default: 60)', '60')
    .option('--no-mail', 'don\'t watch mail changes')
    .option('--no-calendar', 'don\'t watch calendar changes')
    .option('--folder <name>', 'mail folder to watch (default: Inbox)', 'Inbox')
    .option('--jsonl', 'output events as JSON Lines (one JSON object per line)')
    .option('--heartbeat', 'emit periodic heartbeat events')
    .option('--heartbeat-interval <seconds>', 'heartbeat interval in seconds (default: 300)', '300')
    .action(async (options) => {
      const globalOpts = program.opts();

      // Resolve which account to use
      const delegateFor = globalOpts.as ? resolveAlias(globalOpts.as) : undefined;
      const { account, alias } = await resolveAccount(globalOpts.account);
      const client = await createGraphClient(alias, account, { delegateFor });

      // Determine output format:
      //   --jsonl flag → jsonl (designed for piping to agents)
      //   --format json → jsonl (treat json format as jsonl for watch)
      //   everything else → text (human-readable)
      let format = 'text';
      if (options.jsonl || globalOpts.json || globalOpts.format === 'json') {
        format = 'jsonl';
      }

      const interval = parseInt(options.interval, 10);
      if (isNaN(interval) || interval < 30) {
        console.error('⚠️  Minimum interval is 30 seconds (to respect API rate limits).');
        process.exitCode = 1;
        return;
      }

      // Start the watch loop — this runs until Ctrl+C or SIGTERM
      await startWatcher(client, alias, {
        interval,
        mail: options.mail,
        calendar: options.calendar,
        folder: options.folder,
        format,
        heartbeat: options.heartbeat || false,
        heartbeatInterval: parseInt(options.heartbeatInterval, 10) || 300,
      });
    });
}
