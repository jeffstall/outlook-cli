import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    // Exclude long-running soak tests from the default run.
    // Run soak tests explicitly: npx vitest run test/integration/soak/
    exclude: [
      '**/node_modules/**',
      '**/test/integration/soak/**',
    ],

    // ── Sequential execution (CRITICAL for test reliability) ───────────
    //
    // WHY: Integration tests share state files and a single Graph API account:
    //   - ~/.outlook-cli/last-results.json — overwritten by every mail list/search
    //   - ~/.outlook-cli/page-state.json — pagination cursor state
    //   - ~/.outlook-cli/cache-*.enc — MSAL token cache (encrypted)
    //   - ~/.outlook-cli/accounts.json — account configuration
    //   - Graph API rate limits (~60 req/min for personal accounts)
    //
    // If tests run in parallel, they corrupt each other's state files and
    // trigger rate limits. The token cache is especially dangerous: a corrupt
    // cache causes ALL subsequent tests to fail with auth errors.
    //
    // HISTORY:
    //   Vitest 3: used `poolOptions.forks.singleFork: true` (deprecated in v4)
    //   Vitest 4: use `fileParallelism: false` (top-level option, replaces poolOptions)
    //
    // fileParallelism: false ensures test FILES run one at a time.
    // Tests WITHIN a file are already sequential unless marked .concurrent (none are).
    fileParallelism: false,

    // Use 'forks' pool for process isolation between test files.
    // WHY: Each test file gets its own child process, so vi.mock() in one file
    // can't leak into another. This is slower than 'threads' but prevents
    // subtle mock contamination that's hard to debug.
    pool: 'forks',

    reporters: ['default', 'json'],
    outputFile: {
      json: 'test-results/vitest-report.json',
    },
  },
});
