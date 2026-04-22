/**
 * CLI command: telemetry — view and manage telemetry data.
 *
 * Telemetry tracks performance metrics for Graph API calls and CLI commands.
 * Disabled by default; enable with --telemetry flag or OUTLOOK_CLI_TELEMETRY=1.
 *
 * Events tracked:
 *   graph.request  — every successful Graph API call (endpoint, status, duration)
 *   graph.error    — failed Graph API calls (status code, error details)
 *   graph.throttle — rate-limit responses (429, wait duration)
 *   cli.command    — CLI command start
 *   cli.complete   — CLI command finish (duration, success/failure)
 */

import { getTelemetry } from '../telemetry/collector.js';

export function registerTelemetryCommands(program) {
  const telemetry = program
    .command('telemetry')
    .description('View telemetry and performance data');

  telemetry
    .command('show')
    .description('Show recent telemetry events')
    .option('--limit <n>', 'max events to show', '20')
    .option('--event <type>', 'filter by event type (e.g., graph.request)')
    .action(async (options) => {
      const globalOpts = program.opts();
      let collector = getTelemetry();

      // Always connect to SQLite for telemetry show — user wants to see
      // persisted data even if --telemetry wasn't passed to this invocation.
      if (!collector.db) {
        try {
          const { getDatabase } = await import('../db/database.js');
          collector.db = getDatabase();
          collector._ensureTable();
        } catch {
          // SQLite unavailable — show in-memory only
        }
      }

      // Prefer SQLite (persisted across invocations) over in-memory buffer
      const limit = parseInt(options.limit, 10);
      let events = [];
      if (collector.db) {
        events = collector.export({
          fromDb: true,
          limit,
          event: options.event,
        });

        // Populate buffer from DB so getSummary() works correctly
        if (collector.buffer.length === 0) {
          collector.buffer = collector.export({ fromDb: true, limit: 1000 });
        }
      }
      if (events.length === 0) {
        events = collector.getRecent({ limit, event: options.event });
      }

      const isJson = globalOpts.json || globalOpts.format === 'json';

      if (isJson) {
        console.log(JSON.stringify({ events, summary: collector.getSummary() }, null, 2));
        return;
      }

      if (events.length === 0) {
        console.log('No telemetry events recorded.');
        console.log('Enable telemetry with: --telemetry or OUTLOOK_CLI_TELEMETRY=1');
        return;
      }

      // Print summary first
      const summary = collector.getSummary();
      console.log('── Telemetry Summary ──────────────────────────');
      console.log(`Total events:    ${summary.totalEvents}`);
      console.log(`Graph requests:  ${summary.graphRequests}`);
      console.log(`Errors:          ${summary.errors}`);
      console.log(`Throttles:       ${summary.throttles}`);
      console.log(`Avg latency:     ${summary.avgLatencyMs} ms`);
      console.log('');

      // Print recent events
      console.log('── Recent Events ─────────────────────────────');
      for (const e of events) {
        const time = e.timestamp?.substring(11, 19) || '';
        const dur = e.durationMs != null ? ` ${e.durationMs}ms` : '';
        const status = e.graphStatusCode ? ` [${e.graphStatusCode}]` : '';
        const endpoint = e.graphEndpoint ? ` ${e.graphMethod || ''} ${e.graphEndpoint}` : '';
        const cmd = e.command ? ` ${e.command}` : '';
        console.log(`${time} ${e.event}${cmd}${endpoint}${status}${dur}`);
      }
    });

  telemetry
    .command('summary')
    .description('Show performance summary')
    .action(async () => {
      const globalOpts = program.opts();
      const collector = getTelemetry();

      // Connect to SQLite for persistent data
      if (!collector.db) {
        try {
          const { getDatabase } = await import('../db/database.js');
          collector.db = getDatabase();
          collector._ensureTable();
        } catch {
          // SQLite unavailable
        }
      }

      // Load events from DB into buffer for summary calculation
      if (collector.db && collector.buffer.length === 0) {
        const dbEvents = collector.export({ fromDb: true, limit: 1000 });
        collector.buffer = dbEvents;
      }

      const summary = collector.getSummary();

      const isJson = globalOpts.json || globalOpts.format === 'json';
      if (isJson) {
        console.log(JSON.stringify(summary, null, 2));
        return;
      }

      console.log('── Performance Summary ────────────────────────');
      console.log(`Total events:    ${summary.totalEvents}`);
      console.log(`Graph requests:  ${summary.graphRequests}`);
      console.log(`Errors:          ${summary.errors}`);
      console.log(`Throttles:       ${summary.throttles}`);
      console.log(`Avg latency:     ${summary.avgLatencyMs} ms`);
      console.log(`Peak heap:       ${summary.peakHeapMB} MB`);
      console.log(`Avg heap:        ${summary.avgHeapMB} MB`);
      console.log(`Uptime:          ${Math.round(summary.uptimeMs / 1000)} s`);
    });

  telemetry
    .command('clear')
    .description('Clear telemetry buffer')
    .action(async () => {
      const collector = getTelemetry();
      collector.buffer = [];
      collector._totalEvents = 0;
      console.log('Telemetry buffer cleared.');
    });
}
