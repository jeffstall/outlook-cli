#!/usr/bin/env node

/**
 * Compare vitest JSON reports from two runtimes (Node.js vs .NET) and display
 * per-file timing side by side.
 *
 * Usage:
 *   node scripts/compare-results.js --node report-node.json --dotnet report-dotnet.json
 */

import { readFileSync } from 'fs';
import { relative, dirname } from 'path';
import { fileURLToPath } from 'url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = dirname(__dirname);

function parseArgs() {
  const args = process.argv.slice(2);
  let nodeFile = null;
  let dotnetFile = null;

  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--node' && args[i + 1]) nodeFile = args[++i];
    else if (args[i] === '--dotnet' && args[i + 1]) dotnetFile = args[++i];
  }

  if (!nodeFile || !dotnetFile) {
    console.error('Usage: compare-results.js --node <file> --dotnet <file>');
    process.exit(1);
  }
  return { nodeFile, dotnetFile };
}

function loadReport(filePath) {
  const raw = JSON.parse(readFileSync(filePath, 'utf8'));
  const map = new Map();

  for (const suite of raw.testResults) {
    const rel = relative(PROJECT_ROOT, suite.name).replace(/\\/g, '/');
    const passed = suite.assertionResults.filter(t => t.status === 'passed');
    const failed = suite.assertionResults.filter(t => t.status === 'failed');
    const skipped = suite.assertionResults.filter(t => t.status === 'skipped');
    const total = suite.assertionResults.length;
    const durationMs = Math.round(suite.endTime - suite.startTime);
    map.set(rel, { total, passed: passed.length, failed: failed.length, skipped: skipped.length, durationMs });
  }

  return { map, summary: { total: raw.numTotalTests, passed: raw.numPassedTests, failed: raw.numFailedTests, skipped: raw.numPendingTests } };
}

function formatDuration(ms) {
  if (ms >= 10000) return `${(ms / 1000).toFixed(1)}s`;
  if (ms >= 1000) return `${(ms / 1000).toFixed(2)}s`;
  return `${ms}ms`;
}

function statusIcon(nodeEntry, dotnetEntry) {
  const nFail = nodeEntry?.failed || 0;
  const dFail = dotnetEntry?.failed || 0;
  if (nFail > 0 || dFail > 0) return '✗';
  return '✓';
}

function main() {
  const { nodeFile, dotnetFile } = parseArgs();
  const nodeReport = loadReport(nodeFile);
  const dotnetReport = loadReport(dotnetFile);

  // Merge all file paths from both reports
  const allFiles = new Set([...nodeReport.map.keys(), ...dotnetReport.map.keys()]);
  const sorted = [...allFiles].sort();

  // Compute column widths
  let maxPathLen = 4; // "File"
  for (const f of sorted) {
    const display = f.length;
    if (display > maxPathLen) maxPathLen = display;
  }

  // Cap path width for readability
  maxPathLen = Math.min(maxPathLen, 65);

  const lines = [];
  let totalNodeMs = 0;
  let totalDotnetMs = 0;
  let anyFail = false;

  for (const filePath of sorted) {
    const n = nodeReport.map.get(filePath);
    const d = dotnetReport.map.get(filePath);
    const testCount = n?.total || d?.total || 0;
    const icon = statusIcon(n, d);
    if (n?.failed || d?.failed) anyFail = true;

    const nodeTime = n ? formatDuration(n.durationMs) : '—';
    const dotnetTime = d ? formatDuration(d.durationMs) : '—';
    if (n) totalNodeMs += n.durationMs;
    if (d) totalDotnetMs += d.durationMs;

    // Truncate long paths with leading ellipsis
    let display = filePath;
    if (display.length > maxPathLen) {
      display = '…' + display.slice(display.length - maxPathLen + 1);
    }

    lines.push({ display, testCount, icon, nodeTime, dotnetTime, nFail: n?.failed, dFail: d?.failed });
  }

  // Print header
  console.log('');
  console.log(`  ${'File'.padEnd(maxPathLen)}  Tests   Node.js      Dotnet`);
  console.log(`  ${'─'.repeat(maxPathLen)}  ─────  ──────────  ──────────`);

  // Print each file
  for (const line of lines) {
    const failNote = [];
    if (line.nFail) failNote.push(`node:${line.nFail}`);
    if (line.dFail) failNote.push(`dotnet:${line.dFail}`);
    const suffix = failNote.length ? `  FAIL(${failNote.join(', ')})` : '';

    console.log(
      `  ${line.icon} ${line.display.padEnd(maxPathLen)}  ${String(line.testCount).padStart(4)}   ${line.nodeTime.padStart(10)}  ${line.dotnetTime.padStart(10)}${suffix}`
    );
  }

  // Footer totals
  console.log(`  ${'─'.repeat(maxPathLen)}  ─────  ──────────  ──────────`);
  console.log(
    `  ${'Total'.padEnd(maxPathLen + 1)} ${String(sorted.length).padStart(4)}   ${formatDuration(totalNodeMs).padStart(10)}  ${formatDuration(totalDotnetMs).padStart(10)}`
  );

  // Summary
  const ns = nodeReport.summary;
  const ds = dotnetReport.summary;
  console.log('');
  console.log(`  Node.js: ${ns.passed} passed, ${ns.failed} failed, ${ns.skipped} skipped (${ns.total} total)`);
  console.log(`  Dotnet:  ${ds.passed} passed, ${ds.failed} failed, ${ds.skipped} skipped (${ds.total} total)`);

  if (anyFail) {
    console.log('');
    console.log('  ⚠ Some tests failed — see details above.');
  }
  console.log('');
}

main();
