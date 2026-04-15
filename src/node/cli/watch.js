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
    .description('Watch for mail and calendar changes in real-time (delta sync or webhook push)')
    .option('--mode <mode>', 'notification mode: poll (default), fast-poll, or webhook', 'poll')
    .option('--interval <seconds>', 'poll interval in seconds (min: 30 for poll, 5 for fast-poll)', '60')
    .option('--no-mail', 'don\'t watch mail changes')
    .option('--no-calendar', 'don\'t watch calendar changes')
    .option('--folder <name>', 'mail folder to watch (default: Inbox)', 'Inbox')
    .option('--jsonl', 'output events as JSON Lines (one JSON object per line)')
    .option('--heartbeat', 'emit periodic heartbeat events')
    .option('--heartbeat-interval <seconds>', 'heartbeat interval in seconds (default: 300)', '300')
    .option('--tunnel <type>', 'tunnel for webhook mode: cloudflared (default), localtunnel, ngrok', 'cloudflared')
    .option('--webhook-port <port>', 'local port for webhook server (default: random)')
    .option('--config <path>', 'path to watch config JSON file (enables multi-job rules engine)')
    .option('--validate', 'validate the config file and exit (requires --config)')
    .action(async (options) => {
      const globalOpts = program.opts();

      // ── Config-based mode: multi-job rules engine ──────────────────────
      if (options.config) {
        if (options.validate) {
          // Validate-only mode: parse config, report errors, exit
          try {
            const { loadWatchConfig } = await import('../watch/config.js');
            loadWatchConfig(options.config);
            console.log('✅ Watch config is valid.');
          } catch (err) {
            console.error(`❌ Config validation failed: ${err.message}`);
            process.exitCode = 1;
          }
          return;
        }

        // Start the multi-job watch manager
        const { startWatchManager } = await import('../watch/manager.js');
        await startWatchManager(options.config, {
          createClient: async (accountName) => {
            const delegateFor = globalOpts.as ? resolveAlias(globalOpts.as) : undefined;
            const { account, alias } = await resolveAccount(accountName);
            return createGraphClient(alias, account, { delegateFor });
          },
        });
        return;
      }

      // ── Legacy mode: single-account watcher (backward compatible) ──────
      if (options.validate) {
        console.error('⚠️  --validate requires --config <path>.');
        process.exitCode = 1;
        return;
      }

      // Validate mode
      const mode = options.mode;
      if (!['poll', 'fast-poll', 'webhook'].includes(mode)) {
        console.error(`⚠️  Unknown mode "${mode}". Use: poll, fast-poll, or webhook.`);
        process.exitCode = 1;
        return;
      }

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
      const minInterval = mode === 'fast-poll' ? 5 : 30;
      if (isNaN(interval) || interval < minInterval) {
        console.error(`⚠️  Minimum interval for ${mode} mode is ${minInterval} seconds.`);
        process.exitCode = 1;
        return;
      }

      // ── Webhook mode ─────────────────────────────────────────────────────
      if (mode === 'webhook') {
        const { startWebhookWatcher } = await import('../watch/webhook-watcher.js');
        await startWebhookWatcher(client, alias, {
          interval,
          mail: options.mail,
          calendar: options.calendar,
          folder: options.folder,
          format,
          heartbeat: options.heartbeat || false,
          heartbeatInterval: parseInt(options.heartbeatInterval, 10) || 300,
          tunnel: options.tunnel,
          webhookPort: options.webhookPort ? parseInt(options.webhookPort, 10) : 0,
        });
        return;
      }

      // ── Poll / fast-poll mode ────────────────────────────────────────────
      // Start the watch loop — this runs until Ctrl+C or SIGTERM
      await startWatcher(client, alias, {
        mode,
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
