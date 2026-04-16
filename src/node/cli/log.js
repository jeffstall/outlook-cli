/**
 * Log commands — `outlook-cli log search` and `outlook-cli log summary`.
 *
 * `log search` queries the operations log with flexible filters.
 * `log summary` shows telemetry-style aggregates over a configurable window.
 */

import { listOperations, listByCorrelationId, getSummary } from '../db/logger.js';
import { getDatabase } from '../db/database.js';

// ── Text formatters ──

function formatOperationsTable(ops) {
  if (!ops || ops.length === 0) return 'No operations found.';

  const lines = [''];
  const header = [
    pad('Started', 20),
    pad('Account', 22),
    pad('Command', 18),
    pad('Status', 10),
    pad('Duration', 10),
    pad('Correlation', 12),
  ].join(' ');
  lines.push(header);
  lines.push('─'.repeat(96));

  for (const op of ops) {
    lines.push([
      pad(op.started_at || '', 20),
      pad(truncate(op.account || '', 20), 22),
      pad(truncate(op.command || '', 16), 18),
      pad(op.status || '', 10),
      pad(op.duration_ms != null ? `${op.duration_ms}ms` : '-', 10),
      pad(truncate(op.correlation_id || '', 10), 12),
    ].join(' '));
  }

  lines.push('');
  lines.push(`${ops.length} operation(s)`);
  return lines.join('\n');
}

function formatSummaryText(summary) {
  const lines = [''];
  lines.push('  outlook-cli operations summary');
  lines.push(`  Period: last ${summary.days} day(s) (since ${summary.since.substring(0, 10)})`);
  lines.push('  ────────────────────────────────────────────');
  lines.push('');
  lines.push(`  Total operations:    ${summary.total}`);
  lines.push(`  Errors:              ${summary.errors} (${summary.errorRate}%)`);
  lines.push(`  Avg latency:         ${summary.avgLatencyMs != null ? summary.avgLatencyMs + 'ms' : 'n/a'}`);
  lines.push(`  Throttle events:     ${summary.throttled}`);
  lines.push('');

  if (summary.perDay.length > 0) {
    lines.push('  Operations per day:');
    for (const d of summary.perDay) {
      const bar = '█'.repeat(Math.min(Math.ceil(d.count / 2), 40));
      lines.push(`    ${d.day}  ${pad(String(d.count), 5)} ${bar}`);
    }
    lines.push('');
  }

  if (summary.topOperations.length > 0) {
    lines.push('  Top commands:');
    for (const op of summary.topOperations) {
      lines.push(`    ${pad(op.command, 25)} ${op.count}`);
    }
    lines.push('');
  }

  if (summary.perAccount.length > 0) {
    lines.push('  Per-account breakdown:');
    lines.push(`    ${pad('Account', 25)} ${pad('Total', 8)} ${pad('Errors', 8)} ${pad('Avg ms', 8)}`);
    lines.push('    ' + '─'.repeat(51));
    for (const a of summary.perAccount) {
      lines.push(`    ${pad(truncate(a.account, 23), 25)} ${pad(String(a.total), 8)} ${pad(String(a.errors), 8)} ${pad(a.avg_latency_ms != null ? String(Math.round(a.avg_latency_ms)) : '-', 8)}`);
    }
    lines.push('');
  }

  return lines.join('\n');
}

function truncate(str, max) {
  if (!str) return '';
  return str.length > max ? str.substring(0, max - 1) + '…' : str;
}

function pad(str, width) {
  str = str || '';
  return str.length >= width ? str.substring(0, width) : str + ' '.repeat(width - str.length);
}

// ── Command registration ──

export function registerLogCommands(program) {
  const log = program
    .command('log')
    .description('Search and summarize operations log');

  log
    .command('search')
    .description('Search the operations log')
    .option('-a, --account <alias>', 'filter by account')
    .option('-o, --operation <op>', 'filter by command/operation name')
    .option('-s, --since <date>', 'only operations after this date (ISO 8601)')
    .option('--status <status>', 'filter by status (started, completed, failed)')
    .option('--correlation-id <id>', 'find all operations with this correlation ID')
    .option('-n, --limit <n>', 'max results (default: 50)', '50')
    .action((options) => {
      const globalOpts = program.opts();
      const isJson = globalOpts.json || globalOpts.format === 'json';

      let results;
      if (options.correlationId) {
        results = listByCorrelationId(options.correlationId);
      } else {
        results = listOperations({
          account: options.account,
          command: options.operation,
          status: options.status,
          since: options.since,
          top: parseInt(options.limit, 10),
        });
      }

      if (isJson) {
        console.log(JSON.stringify(results, null, 2));
      } else {
        console.log(formatOperationsTable(results));
      }
    });

  log
    .command('summary')
    .description('Show operations summary and statistics')
    .option('-d, --days <n>', 'number of days to summarize (default: 7)', '7')
    .option('--json', 'output as JSON')
    .action((options) => {
      const globalOpts = program.opts();
      const isJson = options.json || globalOpts.json || globalOpts.format === 'json';
      const days = parseInt(options.days, 10);

      const summary = getSummary(days);

      if (isJson) {
        console.log(JSON.stringify(summary, null, 2));
      } else {
        console.log(formatSummaryText(summary));
      }
    });
}
