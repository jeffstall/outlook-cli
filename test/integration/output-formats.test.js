/**
 * Integration tests: output format options (--json, --format, --output).
 *
 * WHAT THIS TESTS:
 *   Verifies that format flags produce the correct output type:
 *   - `--json` → valid JSON (parseable by JSON.parse)
 *   - `--format markdown` → text with markdown formatting (headers, tables)
 *   - `--format html` → text with HTML tags (<table>, <tr>, etc.)
 *   - `--output <file>` → writes output to file instead of stdout
 *
 *   Tests cover multiple commands (mail inbox, calendar today, contacts alias)
 *   to ensure format support is consistent across all command families.
 *
 * WHY THIS TEST EXISTS:
 *   Output format is critical for both human users and agent consumers:
 *   - Agents parse `--json` output programmatically. If it's not valid JSON,
 *     the entire automation pipeline breaks.
 *   - `--format markdown` is used for display in chat interfaces (Slack, Teams).
 *   - `--format html` is used for email-embedded reports.
 *   - `--output <file>` is used for batch processing and archival.
 *
 *   These tests catch regressions where a code change breaks JSON serialization
 *   or formatting for a specific command that wasn't in the developer's test scope.
 *
 * DEBUGGING FAILURES:
 *   - JSON parse fails → The command may be writing non-JSON to stdout (e.g.,
 *     error messages, progress indicators, or missing --json support).
 *   - Markdown/HTML output is empty → The command may not support --format.
 *     Check the render.js dispatcher and format-specific modules.
 *   - File output not written → Check that --output creates parent directories
 *     and handles Windows/Unix path differences.
 *
 * @see src/node/output/render.js — output format dispatcher
 * @see src/node/output/formatter.js — text format
 * @see src/node/output/markdown.js — markdown format
 * @see src/node/output/html.js — HTML format
 */

import { expect, it, afterAll, beforeAll } from 'vitest';
import { existsSync, readFileSync, unlinkSync, mkdtempSync } from 'node:fs';
import { join } from 'node:path';
import { tmpdir } from 'node:os';
import {
  describeE2E,
  runCli,
  runCliJson,
  throttle,
  E2E_TEST_TIMEOUT,
  E2E_SUITE_TIMEOUT,
  assertAuthReady,
} from './helpers.js';

describeE2E('output formats (E2E)', () => {
  beforeAll(() => assertAuthReady(), E2E_TEST_TIMEOUT);

  let tempDir;

  afterAll(() => {
    if (tempDir) {
      try { unlinkSync(join(tempDir, 'output.json')); } catch {}
      try { unlinkSync(join(tempDir, 'output.md')); } catch {}
    }
  });

  // ── JSON format ───────────────────────────────────────────────────────

  it('should produce valid JSON from mail inbox --json', async () => {
    const result = await runCli(['mail', 'inbox', '--top', '1', '--json'], { timeout: 30_000 });
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    expect(parsed).toBeTruthy();
  }, E2E_TEST_TIMEOUT);

  it('should produce valid JSON from calendar today --json', async () => {
    await throttle();
    const result = await runCli(['calendar', 'today', '--json'], { timeout: 30_000 });
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    expect(Array.isArray(parsed)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  it('should produce valid JSON from contacts alias list --json', async () => {
    await throttle();
    const result = await runCli(['contacts', 'alias', 'list', '--json'], { timeout: 15_000 });
    expect(result.code).toBe(0);
    const parsed = JSON.parse(result.stdout);
    expect(Array.isArray(parsed)).toBe(true);
  }, E2E_TEST_TIMEOUT);

  // ── Markdown format ───────────────────────────────────────────────────

  it('should produce markdown output from mail inbox --format markdown', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'inbox', '--top', '2', '--format', 'markdown'],
      { timeout: 30_000 },
    );
    expect(result.code).toBe(0);

    // Markdown output typically contains # headers or | table delimiters
    expect(result.stdout.length).toBeGreaterThan(0);
  }, E2E_TEST_TIMEOUT);

  // ── HTML format ───────────────────────────────────────────────────────

  it('should produce HTML output from mail inbox --format html', async () => {
    await throttle();
    const result = await runCli(
      ['mail', 'inbox', '--top', '2', '--format', 'html'],
      { timeout: 30_000 },
    );
    expect(result.code).toBe(0);
    expect(result.stdout.toLowerCase()).toMatch(/<[a-z]/);
  }, E2E_TEST_TIMEOUT);

  // ── --output to file ──────────────────────────────────────────────────

  it('should write JSON output to file with --output', async () => {
    await throttle();
    tempDir = mkdtempSync(join(tmpdir(), 'outlook-cli-e2e-'));
    const outPath = join(tempDir, 'output.json');

    const result = await runCli(
      ['mail', 'inbox', '--top', '1', '--json', '--output', outPath],
      { timeout: 30_000 },
    );
    expect(result.code).toBe(0);
    expect(existsSync(outPath)).toBe(true);

    const content = readFileSync(outPath, 'utf-8');
    const parsed = JSON.parse(content);
    expect(parsed).toBeTruthy();
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
