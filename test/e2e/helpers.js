/**
 * E2E test helpers for outlook-cli.
 *
 * Environment variables:
 *   OUTLOOK_CLI_E2E=1          — required to run E2E tests (skipped otherwise)
 *   OUTLOOK_CLI_BIN            — path to CLI binary (default: node src/node/cli/index.js)
 *   OUTLOOK_CLI_TEST_ACCOUNT   — account alias to test with (default: omitted → default account)
 */

import { execFile } from 'node:child_process';
import { resolve } from 'node:path';
import { describe } from 'vitest';

// ── skip guard ──────────────────────────────────────────────────────────────

export const E2E_ENABLED = process.env.OUTLOOK_CLI_E2E === '1';

/**
 * Call at the top of every E2E describe block:
 *   describeE2E('suite name', () => { ... })
 * The entire suite is skipped when OUTLOOK_CLI_E2E !== '1'.
 */
export const describeE2E = E2E_ENABLED ? describe : describe.skip;

// ── CLI spawning ────────────────────────────────────────────────────────────

const PROJECT_ROOT = resolve(import.meta.dirname, '..', '..');

/**
 * Build the argv array used to spawn the CLI.
 * If OUTLOOK_CLI_BIN is set it is used as-is (e.g. a compiled .NET binary).
 * Otherwise we run the Node.js entry point via `node`.
 */
function cliCommand() {
  const bin = process.env.OUTLOOK_CLI_BIN;
  if (bin) return { cmd: bin, baseArgs: [] };
  return {
    cmd: process.execPath, // current node binary
    baseArgs: [resolve(PROJECT_ROOT, 'src', 'node', 'cli', 'index.js')],
  };
}

/**
 * Spawn the CLI and return { stdout, stderr, code }.
 *
 * @param {string[]} args  CLI arguments (e.g. ['mail', 'inbox', '--json'])
 * @param {object}   opts
 * @param {number}   [opts.timeout=60_000]  ms before the child is killed
 * @returns {Promise<{ stdout: string, stderr: string, code: number | null }>}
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
 * Convenience: run CLI with --json and parse stdout.
 * Throws if the command exits non-zero or stdout is not valid JSON.
 */
export async function runCliJson(args, opts) {
  const argsWithJson = [...args, '--json', '--yes'];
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
 * Wait between Graph API calls to stay under the ~60 req/min throttle limit.
 * Default pause is 1.5 s which leaves headroom.
 */
export async function throttle(ms = 1500) {
  await sleep(ms);
}

/**
 * Poll a predicate with exponential back-off.
 *
 * @param {() => Promise<any>} fn        async function; return truthy to stop
 * @param {object}             opts
 * @param {number} [opts.initialDelay=2000]  first wait (ms)
 * @param {number} [opts.maxDelay=30000]     cap per-iteration wait
 * @param {number} [opts.maxTotal=120000]    total time budget (ms)
 * @param {number} [opts.factor=2]           back-off multiplier
 * @returns {Promise<any>}  the truthy value returned by fn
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
 */
export function uniqueSubject(label = 'test') {
  return `[outlook-cli-e2e] ${label} ${Date.now()}`;
}

// ── E2E timeout ─────────────────────────────────────────────────────────────

/** Default per-test timeout for E2E tests (5 minutes). */
export const E2E_TEST_TIMEOUT = 5 * 60 * 1000;

/** Default per-suite timeout for E2E suites (15 minutes). */
export const E2E_SUITE_TIMEOUT = 15 * 60 * 1000;
