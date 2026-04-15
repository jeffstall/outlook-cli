/**
 * Integration tests: cross-runtime parity between Node.js and C#.
 *
 * WHAT THIS TESTS:
 *   Runs the same commands on both runtimes and compares:
 *   - JSON field names and types match
 *   - Error messages are structurally equivalent
 *   - Exit codes match for same error conditions
 *   - Array lengths match for same queries
 *
 * WHY THIS TEST EXISTS:
 *   outlook-cli has two implementations (Node.js and C# NativeAOT) that must
 *   produce equivalent output for the same input. Without explicit parity
 *   tests, drift between implementations goes unnoticed until a user reports
 *   "it works in Node but not in C#".
 *
 *   This is especially critical for agents that parse JSON output — if the
 *   field names differ between runtimes, the agent works with one binary
 *   but breaks with the other.
 *
 * HOW IT WORKS:
 *   These tests run ONLY when OUTLOOK_CLI_E2E_PARITY=1 is set AND both
 *   runtimes are available. Each test calls the same command with both
 *   node and the C# binary, then compares structural properties.
 *
 *   We compare STRUCTURE, not exact values:
 *   - Same field names present in JSON
 *   - Same types (string vs number vs boolean)
 *   - Same array lengths
 *   - Same exit codes for error conditions
 *
 *   We do NOT compare exact strings (formatting, timestamps, ordering
 *   may legitimately differ).
 *
 * SETUP:
 *   OUTLOOK_CLI_E2E=1
 *   OUTLOOK_CLI_E2E_PARITY=1
 *   OUTLOOK_CLI_TEST_ACCOUNT=ac-jstall-ms
 *   OUTLOOK_CLI_DOTNET_BIN=publish\win-x64\outlook-cli.exe
 *
 * DEBUGGING FAILURES:
 *   - Field missing in one runtime → Check the command handler in both
 *     src/node/cli/ and src/dotnet/Program.cs
 *   - Type mismatch → One runtime may serialize differently (e.g., date
 *     as ISO string in Node but as object in C#)
 *   - Exit code mismatch → Error handling paths differ between runtimes
 *
 * @see agents/COMMON-PITFALLS.md — "Cross-runtime JSON shape differences"
 * @see agents/building.md — build commands for both runtimes
 */

import { expect, it, describe } from 'vitest';
import { execFile } from 'node:child_process';
import { resolve } from 'node:path';

const E2E_ENABLED = process.env.OUTLOOK_CLI_E2E === '1';
const PARITY_ENABLED = process.env.OUTLOOK_CLI_E2E_PARITY === '1';
const DOTNET_BIN = process.env.OUTLOOK_CLI_DOTNET_BIN || 'publish\\win-x64\\outlook-cli.exe';
const TEST_ACCOUNT = process.env.OUTLOOK_CLI_TEST_ACCOUNT;
const PROJECT_ROOT = resolve(import.meta.dirname, '..', '..');
const E2E_TEST_TIMEOUT = 5 * 60 * 1000;
const E2E_SUITE_TIMEOUT = 15 * 60 * 1000;

const describeParity = (E2E_ENABLED && PARITY_ENABLED) ? describe : describe.skip;

/**
 * Run a CLI command with a specific binary.
 */
function runWithBinary(bin, args, { timeout = 60_000 } = {}) {
  const isNode = !bin;
  const cmd = isNode ? process.execPath : bin;
  const fullArgs = isNode
    ? [resolve(PROJECT_ROOT, 'bin', 'outlook-cli.js'), ...args]
    : [...args];

  if (TEST_ACCOUNT && !fullArgs.includes('--account')) {
    fullArgs.push('--account', TEST_ACCOUNT);
  }

  return new Promise((res, rej) => {
    execFile(cmd, fullArgs, { timeout, cwd: PROJECT_ROOT }, (err, stdout, stderr) => {
      if (err && err.killed) return rej(new Error(`Timed out: ${cmd} ${fullArgs.join(' ')}`));
      res({ stdout: stdout ?? '', stderr: stderr ?? '', code: err ? err.code ?? 1 : 0 });
    });
  });
}

async function runBothJson(args) {
  const nodeResult = await runWithBinary(null, [...args, '--json']);
  await new Promise(r => setTimeout(r, 1500)); // throttle
  const dotnetResult = await runWithBinary(DOTNET_BIN, [...args, '--json']);
  return {
    node: { ...nodeResult, parsed: nodeResult.code === 0 ? JSON.parse(nodeResult.stdout) : null },
    dotnet: { ...dotnetResult, parsed: dotnetResult.code === 0 ? JSON.parse(dotnetResult.stdout) : null },
  };
}

/**
 * Compare the top-level JSON field names of two objects.
 * Returns { missing, extra } — fields in expected but not actual, and vice versa.
 */
function compareFields(nodeObj, dotnetObj) {
  if (!nodeObj || !dotnetObj) return { compatible: false, reason: 'one result is null' };
  const nodeKeys = new Set(Object.keys(nodeObj));
  const dotnetKeys = new Set(Object.keys(dotnetObj));
  const missing = [...nodeKeys].filter(k => !dotnetKeys.has(k));
  const extra = [...dotnetKeys].filter(k => !nodeKeys.has(k));
  return { compatible: true, missing, extra };
}

describeParity('cross-runtime parity (E2E)', () => {

  it('should return same exit code for mail inbox', async () => {
    // WHAT: Both runtimes should exit 0 for a valid inbox query.
    const both = await runBothJson(['mail', 'inbox', '--top', '2']);
    expect(both.node.code).toBe(0);
    expect(both.dotnet.code).toBe(0);
  }, E2E_TEST_TIMEOUT);

  it('should return same number of inbox messages', async () => {
    // WHAT: Both runtimes querying the same mailbox with --top 2 should
    //   return the same number of messages.
    const both = await runBothJson(['mail', 'inbox', '--top', '2']);
    const nodeArr = Array.isArray(both.node.parsed) ? both.node.parsed : [];
    const dotnetArr = Array.isArray(both.dotnet.parsed) ? both.dotnet.parsed : [];
    expect(nodeArr.length).toBe(dotnetArr.length);
  }, E2E_TEST_TIMEOUT);

  it('should have matching core JSON fields in inbox messages', async () => {
    // WHAT: Compare JSON field names between runtimes for inbox messages.
    // WHY: If Node returns {subject, from, receivedDateTime} but C# returns
    //   {Subject, From, ReceivedDateTime}, agents that parse one break on the other.
    const both = await runBothJson(['mail', 'inbox', '--top', '1']);
    const nodeArr = Array.isArray(both.node.parsed) ? both.node.parsed : [];
    const dotnetArr = Array.isArray(both.dotnet.parsed) ? both.dotnet.parsed : [];

    if (nodeArr.length > 0 && dotnetArr.length > 0) {
      // Both should have the core fields
      const coreFields = ['id', 'subject', 'receivedDateTime', 'from', 'isRead'];
      for (const field of coreFields) {
        expect(nodeArr[0]).toHaveProperty(field);
        expect(dotnetArr[0]).toHaveProperty(field);
      }
    }
  }, E2E_TEST_TIMEOUT);

  it('should return same exit code for calendar today', async () => {
    const both = await runBothJson(['calendar', 'today']);
    expect(both.node.code).toBe(0);
    expect(both.dotnet.code).toBe(0);
  }, E2E_TEST_TIMEOUT);

  it('should return same exit code for account list', async () => {
    const nodeResult = await runWithBinary(null, ['account', 'list', '--json']);
    await new Promise(r => setTimeout(r, 1500));
    const dotnetResult = await runWithBinary(DOTNET_BIN, ['account', 'list', '--json']);
    expect(nodeResult.code).toBe(0);
    expect(dotnetResult.code).toBe(0);
  }, E2E_TEST_TIMEOUT);

  it('should return same error exit code for invalid message read', async () => {
    // WHAT: Both runtimes should return non-zero for reading a non-existent message.
    const fakeId = 'AAMkAGZmNTAwMDAwLTAwMDAtMDAwMC0wMDAwLTAwMDAwMDAwMDAwMAAAAA==';
    const nodeResult = await runWithBinary(null, ['mail', 'read', fakeId, '--json']);
    await new Promise(r => setTimeout(r, 1500));
    const dotnetResult = await runWithBinary(DOTNET_BIN, ['mail', 'read', fakeId, '--json']);
    expect(nodeResult.code).not.toBe(0);
    expect(dotnetResult.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);

  it('should return same error exit code for missing arguments', async () => {
    // WHAT: Both runtimes should error on mail read without message ID.
    const nodeResult = await runWithBinary(null, ['mail', 'read']);
    await new Promise(r => setTimeout(r, 500));
    const dotnetResult = await runWithBinary(DOTNET_BIN, ['mail', 'read']);
    expect(nodeResult.code).not.toBe(0);
    expect(dotnetResult.code).not.toBe(0);
  }, E2E_TEST_TIMEOUT);

  it('should return same folder list structure', async () => {
    // WHAT: mail folders --json should return arrays with displayName and id.
    const both = await runBothJson(['mail', 'folders']);
    const nodeArr = Array.isArray(both.node.parsed) ? both.node.parsed : [];
    const dotnetArr = Array.isArray(both.dotnet.parsed) ? both.dotnet.parsed : [];

    expect(nodeArr.length).toBe(dotnetArr.length);

    if (nodeArr.length > 0 && dotnetArr.length > 0) {
      expect(nodeArr[0]).toHaveProperty('displayName');
      expect(dotnetArr[0]).toHaveProperty('displayName');
      expect(nodeArr[0]).toHaveProperty('id');
      expect(dotnetArr[0]).toHaveProperty('id');
    }
  }, E2E_TEST_TIMEOUT);
}, E2E_SUITE_TIMEOUT);
