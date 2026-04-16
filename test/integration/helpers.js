/**
 * E2E / integration test helpers for outlook-cli.
 *
 * This module provides the shared infrastructure that every integration test
 * file imports. It handles:
 *   - **Skip guard**: tests only run when OUTLOOK_CLI_E2E=1 is set, preventing
 *     accidental API calls in CI or local `npm test` runs.
 *   - **CLI spawning**: abstracts whether we're testing the Node.js entry point
 *     or a compiled C# NativeAOT binary, injecting `--account` automatically.
 *   - **Rate-limit compliance**: `throttle()` enforces a 1.5 s pause between
 *     Graph API calls to stay under the ~60 req/min personal-account limit.
 *   - **Eventual consistency**: `pollUntil()` retries with exponential back-off
 *     for operations where Graph may take seconds to propagate changes (e.g.,
 *     newly sent messages appearing in search, or calendar events becoming
 *     visible in `calendarView`).
 *
 * Environment variables:
 *   OUTLOOK_CLI_E2E=1          — required to run integration tests (skipped otherwise)
 *   OUTLOOK_CLI_BIN            — path to CLI binary (default: node bin/outlook-cli.js)
 *                                 Set to a C# binary path to test the .NET implementation:
 *                                 e.g. OUTLOOK_CLI_BIN="publish\win-x64\outlook-cli.exe"
 *   OUTLOOK_CLI_TEST_ACCOUNT   — account alias to test with (e.g. "ac-jstall-ms").
 *                                 Injected as `--account <alias>` on every CLI invocation.
 *
 * Debugging tips:
 *   - If tests time out, check Graph API status: https://status.office.com
 *   - If auth fails, re-run: outlook-cli auth login --account <test-account>
 *   - Set DEBUG=1 in environment to see full CLI stdout/stderr on failures.
 *   - Rate-limit errors (HTTP 429) usually mean too many parallel test files;
 *     run one file at a time: npx vitest run test/integration/mail-read.test.js
 *
 * @see https://learn.microsoft.com/en-us/graph/api/overview — Graph API reference
 * @see https://learn.microsoft.com/en-us/graph/throttling — throttling limits
 */

import { execFile } from 'node:child_process';
import { resolve } from 'node:path';
import { describe } from 'vitest';

// ── skip guard ──────────────────────────────────────────────────────────────

export const E2E_ENABLED = process.env.OUTLOOK_CLI_E2E === '1';

if (!E2E_ENABLED) {
  console.log('⊘ Integration tests: requires real Microsoft account — run: $env:OUTLOOK_CLI_E2E=\'1\'');
}

/**
 * Wrapper around `describe` that skips the entire suite unless OUTLOOK_CLI_E2E=1.
 *
 * Usage (every integration test file):
 *   describeE2E('suite name', () => { ... })
 *
 * WHY: Integration tests hit a real Microsoft Graph account. They must never
 * run during normal `npm test` — only when explicitly opted in via env var.
 * This prevents accidental API calls, rate-limit issues, and test flakiness
 * in CI environments that lack credentials.
 */
export const describeE2E = E2E_ENABLED ? describe : describe.skip;

// ── CLI spawning ────────────────────────────────────────────────────────────

const PROJECT_ROOT = resolve(import.meta.dirname, '..', '..');

/**
 * Build the argv array used to spawn the CLI.
 *
 * Cross-runtime support: OUTLOOK_CLI_BIN selects the runtime under test.
 *   - Unset → Node.js:  `node bin/outlook-cli.js <args>`
 *   - Set   → C# binary: `<bin> <args>` (no node prefix)
 *
 * This allows the exact same test suite to validate both implementations.
 */
function cliCommand() {
  const bin = process.env.OUTLOOK_CLI_BIN;
  if (bin) return { cmd: bin, baseArgs: [] };
  return {
    cmd: process.execPath, // current node binary
    baseArgs: [resolve(PROJECT_ROOT, 'bin', 'outlook-cli.js')],
  };
}

/**
 * Spawn the CLI as a child process and capture output.
 *
 * Automatically injects `--account <alias>` from OUTLOOK_CLI_TEST_ACCOUNT
 * so every command targets the correct test mailbox without repeating the flag.
 *
 * @param {string[]} args     CLI arguments (e.g. ['mail', 'inbox', '--json'])
 * @param {object}   opts
 * @param {number}   [opts.timeout=60_000]  ms before SIGKILL — generous default
 *                            because Graph API calls can take 2–5 s each.
 * @returns {Promise<{ stdout: string, stderr: string, code: number | null }>}
 *
 * Debugging: If a test fails with a timeout error, the error message includes
 * the full command line so you can reproduce it manually in a terminal.
 */
export function runCli(args = [], { timeout = 60_000 } = {}) {
  const { cmd, baseArgs } = cliCommand();
  const fullArgs = [...baseArgs, ...args];

  // Inject --account if a test account is configured
  const account = process.env.OUTLOOK_CLI_TEST_ACCOUNT;
  if (account && !fullArgs.includes('--account')) {
    fullArgs.push('--account', account);
  }

  return new Promise((resolve, reject) => {
    execFile(cmd, fullArgs, { timeout, cwd: PROJECT_ROOT }, (err, stdout, stderr) => {
      if (err && err.killed) {
        return reject(new Error(`CLI timed out after ${timeout} ms: ${cmd} ${fullArgs.join(' ')}`));
      }
      resolve({
        stdout: stdout ?? '',
        stderr: stderr ?? '',
        code: err ? err.code ?? 1 : 0,
      });
    });
  });
}

/**
 * Run CLI with `--json` appended, parse stdout as JSON, and return the object.
 *
 * Throws with full stdout+stderr context if:
 *   - The process exits non-zero (API error, auth failure, invalid args)
 *   - stdout is not valid JSON (usually means the command wrote human text
 *     instead of JSON — check whether `--json` is supported for that command)
 *
 * IMPORTANT — cross-runtime JSON shape differences:
 *   Node.js often wraps Graph responses: { success: true, messageId, ... }
 *   C# may return the raw Graph API object: { id, subject, ... }
 *   Tests must accept BOTH shapes. Use patterns like:
 *     const id = result.messageId ?? result.id;
 *     expect(result.success === true || result.id).toBeTruthy();
 *
 * @see agents/COMMON-PITFALLS.md — "Cross-runtime JSON shape differences"
 */
export async function runCliJson(args, opts) {
  const argsWithJson = [...args, '--json'];
  const result = await runCli(argsWithJson, opts);
  if (result.code !== 0) {
    throw new Error(
      `CLI exited with code ${result.code}\nstdout: ${result.stdout}\nstderr: ${result.stderr}`,
    );
  }
  try {
    return JSON.parse(result.stdout);
  } catch {
    throw new Error(`Failed to parse CLI JSON output:\n${result.stdout}`);
  }
}

// ── throttle / polling helpers ──────────────────────────────────────────────

/** Sleep for the given number of milliseconds. */
export function sleep(ms) {
  return new Promise((r) => setTimeout(r, ms));
}

/**
 * Wait between Graph API calls to stay under the throttle limit.
 *
 * Microsoft Graph enforces per-user rate limits (~60 requests/minute for
 * personal accounts, higher for organizational). Exceeding the limit returns
 * HTTP 429 with a Retry-After header. The CLI handles 429 internally, but
 * tests should avoid triggering it because retry delays slow the suite.
 *
 * Default 1.5 s leaves headroom for the ~1 req/s sustainable rate.
 * Pass a shorter delay (e.g. 500) for cleanup loops where speed matters
 * more than staying well within the limit.
 *
 * @see https://learn.microsoft.com/en-us/graph/throttling
 */
export async function throttle(ms = 1500) {
  await sleep(ms);
}

/**
 * Poll a predicate with exponential back-off until it returns truthy.
 *
 * WHY: Graph API has eventual consistency for many operations:
 *   - Sent messages take 3–30 s to appear in inbox search
 *   - Created calendar events may take 5–10 s to appear in calendarView
 *   - Moved messages may take a few seconds to appear in the target folder
 *
 * The Graph API documentation describes this as "eventual consistency" —
 * writes are acknowledged immediately, but queries against different endpoints
 * may not reflect the change for several seconds.
 *
 * HOW IT WORKS: Calls `fn()` repeatedly with increasing delays:
 *   attempt 1: wait initialDelay (2s) → call fn
 *   attempt 2: wait initialDelay * factor (4s) → call fn
 *   attempt 3: wait 8s → call fn
 *   ...capped at maxDelay (30s), total budget maxTotal (120s)
 *
 * DEBUGGING: If pollUntil times out, it means the expected data never appeared.
 * Common causes:
 *   1. The preceding write failed silently (check the test's create/send step)
 *   2. Graph is slower than usual (increase maxTotal)
 *   3. The query doesn't match (e.g. searching for wrong subject)
 *   4. Personal accounts have different indexing behavior than org accounts
 *
 * @param {() => Promise<any>} fn        async function; return truthy to stop
 * @param {object}             opts
 * @param {number} [opts.initialDelay=2000]  first wait (ms)
 * @param {number} [opts.maxDelay=30000]     cap per-iteration wait
 * @param {number} [opts.maxTotal=120000]    total time budget (ms)
 * @param {number} [opts.factor=2]           back-off multiplier
 * @returns {Promise<any>}  the truthy value returned by fn
 *
 * @see https://learn.microsoft.com/en-us/graph/delta-query-overview
 */
export async function pollUntil(fn, {
  initialDelay = 2000,
  maxDelay = 30_000,
  maxTotal = 120_000,
  factor = 2,
} = {}) {
  const deadline = Date.now() + maxTotal;
  let delay = initialDelay;

  while (Date.now() < deadline) {
    const result = await fn();
    if (result) return result;
    const remaining = deadline - Date.now();
    if (remaining <= 0) break;
    await sleep(Math.min(delay, maxDelay, remaining));
    delay *= factor;
  }
  throw new Error(`pollUntil timed out after ${maxTotal} ms`);
}

// ── test identifiers ────────────────────────────────────────────────────────

/**
 * Generate a unique subject line that can be searched for later.
 * Format: "[outlook-cli-e2e] <label> <timestamp>"
 *
 * WHY: Every test that creates mail or events needs a unique identifier so
 * that `mail search` and `calendar week` can find exactly the right item.
 * The timestamp ensures no collision with prior test runs or concurrent
 * sessions (e.g. two developers running integration tests simultaneously
 * against the same shared test account).
 *
 * The "[outlook-cli-e2e]" prefix makes it easy to manually find and clean up
 * stale test artifacts if a test run crashes before cleanup.
 */
export function uniqueSubject(label = 'test') {
  return `[outlook-cli-e2e] ${label} ${Date.now()}`;
}

// ── E2E timeout ─────────────────────────────────────────────────────────────

/**
 * Default per-test timeout (5 minutes).
 *
 * WHY so generous: Individual tests may include pollUntil waits of up to 2
 * minutes for eventual consistency, plus multiple Graph API calls at ~1 s each.
 * A test that creates→sends→waits→reads→cleans up can easily take 1–2 minutes.
 */
export const E2E_TEST_TIMEOUT = 5 * 60 * 1000;

/**
 * Default per-suite timeout (15 minutes).
 *
 * Applied to describe blocks and afterAll hooks. afterAll cleanup loops
 * delete multiple items with throttle pauses, which can take several minutes
 * for lifecycle suites with 5–10 test artifacts.
 *
 * NOTE: Vitest's default hookTimeout is only 10 seconds. If afterAll doesn't
 * receive this explicit timeout, cleanup will be killed mid-delete, leaving
 * stale test messages in the account. Always pass E2E_SUITE_TIMEOUT as the
 * second argument to afterAll().
 *
 * @see agents/COMMON-PITFALLS.md — "afterAll hook timeouts"
 */
export const E2E_SUITE_TIMEOUT = 15 * 60 * 1000;
