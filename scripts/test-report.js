#!/usr/bin/env node

/**
 * Test Report Generator — reads vitest JSON output and produces a
 * comprehensive test dashboard with statistics, timing, and coverage gaps.
 *
 * Usage:
 *   node scripts/test-report.js                  # Console table (default)
 *   node scripts/test-report.js --json            # JSON output
 *   node scripts/test-report.js --markdown         # Markdown (for PR comments)
 *   node scripts/test-report.js --input FILE       # Custom input file
 */

import { readFileSync, existsSync } from 'fs';
import { join, relative, dirname } from 'path';
import { fileURLToPath } from 'url';

const __dirname = dirname(fileURLToPath(import.meta.url));
const PROJECT_ROOT = join(__dirname, '..');

const DEFAULT_REPORT = join(PROJECT_ROOT, 'test-results', 'vitest-report.json');

function parseArgs() {
  const args = process.argv.slice(2);
  let format = 'console';
  let inputFile = DEFAULT_REPORT;

  for (let i = 0; i < args.length; i++) {
    if (args[i] === '--json') format = 'json';
    else if (args[i] === '--markdown') format = 'markdown';
    else if (args[i] === '--input' && args[i + 1]) inputFile = args[++i];
  }
  return { format, inputFile };
}

/** Categorize a test file by its path. */
function categorize(filePath) {
  const rel = relative(PROJECT_ROOT, filePath).replace(/\\/g, '/');
  if (rel.startsWith('test/integration/')) return 'integration';
  if (rel.startsWith('test/stress/soak/')) return 'soak';
  if (rel.startsWith('test/stress/performance/')) return 'performance';
  if (rel.startsWith('test/stress/')) return 'stress';
  if (rel.startsWith('test/unit/')) return 'unit';
  if (rel.startsWith('test/shared/')) return 'shared';
  return 'other';
}

/** Extract module name from test file path (e.g., "test/unit/graph/mail.test.js" → "graph"). */
function extractModule(filePath) {
  const rel = relative(PROJECT_ROOT, filePath).replace(/\\/g, '/');
  const parts = rel.split('/');

  // test/<category>/<module>/file.test.js → module
  if (parts.length >= 4) return parts[2];

  // test/<category>/file.test.js → file
  if (parts.length >= 3) return parts[2].replace(/\.test\.\w+$/, '');
  return 'unknown';
}

/** Build the report data structure from vitest JSON. */
function buildReport(data) {
  const testSuites = data.testResults || [];

  let totalTests = 0, passed = 0, failed = 0, skipped = 0;
  const fileResults = [];
  const categoryCounts = {};
  const moduleCounts = {};
  const allTests = [];

  for (const suite of testSuites) {
    const filePath = suite.name || suite.filename || '';
    const category = categorize(filePath);
    const mod = extractModule(filePath);
    const rel = relative(PROJECT_ROOT, filePath).replace(/\\/g, '/');

    let filePass = 0, fileFail = 0, fileSkip = 0;
    const assertions = suite.assertionResults || suite.testResults || [];

    for (const test of assertions) {
      totalTests++;
      const status = test.status || test.state;
      if (status === 'passed') { passed++; filePass++; }
      else if (status === 'failed') { failed++; fileFail++; }
      else { skipped++; fileSkip++; }

      allTests.push({
        name: test.fullName || test.title || test.name || '',
        file: rel,
        category,
        module: mod,
        status,
        duration: test.duration || 0,
      });
    }

    const fileDuration = suite.endTime && suite.startTime
      ? suite.endTime - suite.startTime
      : (suite.duration || 0);

    fileResults.push({
      file: rel,
      category,
      module: mod,
      tests: filePass + fileFail + fileSkip,
      passed: filePass,
      failed: fileFail,
      skipped: fileSkip,
      duration: fileDuration,
    });

    categoryCounts[category] = (categoryCounts[category] || 0) + filePass + fileFail + fileSkip;
    moduleCounts[mod] = (moduleCounts[mod] || 0) + filePass + fileFail + fileSkip;
  }

  // Top 10 slowest tests
  const slowest = [...allTests]
    .sort((a, b) => b.duration - a.duration)
    .slice(0, 10);

  // Failed tests detail
  const failures = allTests.filter(t => t.status === 'failed');

  const totalDuration = data.startTime && data.endTime
    ? data.endTime - data.startTime
    : fileResults.reduce((sum, f) => sum + f.duration, 0);

  return {
    summary: {
      totalTests,
      passed,
      failed,
      skipped,
      passRate: totalTests ? ((passed / totalTests) * 100).toFixed(1) : '0.0',
      totalDuration,
      totalFiles: fileResults.length,
    },
    categoryCounts,
    moduleCounts,
    fileResults: fileResults.sort((a, b) => a.file.localeCompare(b.file)),
    slowest,
    failures,
  };
}

/** Pad string to width for console tables. */
function pad(str, width, align = 'left') {
  const s = String(str);
  if (align === 'right') return s.padStart(width);
  return s.padEnd(width);
}

/** Format duration in ms to human-readable. */
function fmtDuration(ms) {
  if (ms >= 60000) return `${(ms / 60000).toFixed(1)}m`;
  if (ms >= 1000) return `${(ms / 1000).toFixed(1)}s`;
  return `${Math.round(ms)}ms`;
}

function renderConsole(report) {
  const { summary, categoryCounts, fileResults, slowest, failures } = report;
  const lines = [];

  lines.push('');
  lines.push('═══════════════════════════════════════════════════════════');
  lines.push('                 OUTLOOK-CLI TEST REPORT                  ');
  lines.push('═══════════════════════════════════════════════════════════');
  lines.push('');

  // Summary
  const icon = summary.failed > 0 ? '✗' : '✓';
  lines.push(`  ${icon} ${summary.passed}/${summary.totalTests} passed (${summary.passRate}%)  |  ${summary.failed} failed  |  ${summary.skipped} skipped`);
  lines.push(`    ${summary.totalFiles} test files  |  Total: ${fmtDuration(summary.totalDuration)}`);
  lines.push('');

  // Category breakdown
  lines.push('  Categories:');
  for (const [cat, count] of Object.entries(categoryCounts).sort()) {
    lines.push(`    ${pad(cat, 14)} ${pad(count, 5, 'right')} tests`);
  }
  lines.push('');

  // Per-file breakdown (only if reasonably small, or show failures + top files)
  if (failures.length > 0) {
    lines.push('  ✗ FAILURES:');
    for (const f of failures) {
      lines.push(`    ${f.file}`);
      lines.push(`      ${f.name}`);
    }
    lines.push('');
  }

  // Slowest tests
  if (slowest.length > 0) {
    lines.push('  Slowest Tests:');
    for (const t of slowest) {
      lines.push(`    ${pad(fmtDuration(t.duration), 8, 'right')}  ${t.name.substring(0, 70)}`);
      lines.push(`             ${t.file}`);
    }
    lines.push('');
  }

  // File summary table
  lines.push('  File Results:');
  lines.push(`    ${'File'.padEnd(55)} ${'Tests'.padStart(5)} ${'Pass'.padStart(5)} ${'Fail'.padStart(5)} ${'Time'.padStart(8)}`);
  lines.push(`    ${'─'.repeat(55)} ${'─'.repeat(5)} ${'─'.repeat(5)} ${'─'.repeat(5)} ${'─'.repeat(8)}`);
  for (const f of fileResults) {
    const shortFile = f.file.length > 55 ? '…' + f.file.slice(-54) : f.file;
    const failMark = f.failed > 0 ? '✗' : ' ';
    lines.push(`  ${failMark} ${pad(shortFile, 55)} ${pad(f.tests, 5, 'right')} ${pad(f.passed, 5, 'right')} ${pad(f.failed, 5, 'right')} ${pad(fmtDuration(f.duration), 8, 'right')}`);
  }
  lines.push('');
  lines.push('═══════════════════════════════════════════════════════════');

  return lines.join('\n');
}

function renderMarkdown(report) {
  const { summary, categoryCounts, fileResults, slowest, failures } = report;
  const lines = [];

  lines.push('## 📊 Outlook-CLI Test Report');
  lines.push('');
  const icon = summary.failed > 0 ? '❌' : '✅';
  lines.push(`${icon} **${summary.passed}/${summary.totalTests} passed** (${summary.passRate}%) | ${summary.failed} failed | ${summary.skipped} skipped | ${fmtDuration(summary.totalDuration)}`);
  lines.push('');

  // Categories
  lines.push('### Categories');
  lines.push('| Category | Tests |');
  lines.push('|----------|------:|');
  for (const [cat, count] of Object.entries(categoryCounts).sort()) {
    lines.push(`| ${cat} | ${count} |`);
  }
  lines.push('');

  // Failures
  if (failures.length > 0) {
    lines.push('### ❌ Failures');
    for (const f of failures) {
      lines.push(`- **${f.name}** — \`${f.file}\``);
    }
    lines.push('');
  }

  // Slowest tests
  if (slowest.length > 0) {
    lines.push('### 🐢 Slowest Tests');
    lines.push('| Duration | Test | File |');
    lines.push('|---------:|------|------|');
    for (const t of slowest) {
      lines.push(`| ${fmtDuration(t.duration)} | ${t.name.substring(0, 60)} | \`${t.file}\` |`);
    }
    lines.push('');
  }

  // File table
  lines.push('<details><summary>📁 Per-file results</summary>');
  lines.push('');
  lines.push('| File | Tests | Pass | Fail | Duration |');
  lines.push('|------|------:|-----:|-----:|---------:|');
  for (const f of fileResults) {
    const icon = f.failed > 0 ? '❌' : '✅';
    lines.push(`| ${icon} \`${f.file}\` | ${f.tests} | ${f.passed} | ${f.failed} | ${fmtDuration(f.duration)} |`);
  }
  lines.push('</details>');

  return lines.join('\n');
}

function renderJson(report) {
  return JSON.stringify(report, null, 2);
}

// ─── Main ────────────────────────────────────────────────────────────

const { format, inputFile } = parseArgs();

if (!existsSync(inputFile)) {
  console.error(`Error: Test report not found at ${inputFile}`);
  console.error('Run tests first: npm run test:report');
  process.exit(1);
}

let data;
try {
  data = JSON.parse(readFileSync(inputFile, 'utf-8'));
} catch (err) {
  console.error(`Error: Could not parse ${inputFile}: ${err.message}`);
  process.exit(1);
}

const report = buildReport(data);

switch (format) {
  case 'json': console.log(renderJson(report)); break;
  case 'markdown': console.log(renderMarkdown(report)); break;
  default: console.log(renderConsole(report)); break;
}

process.exit(report.summary.failed > 0 ? 1 : 0);
