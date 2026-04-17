import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    // Exclude long-running soak tests from the default run.
    // Run soak tests explicitly: npx vitest run test/integration/soak/
    exclude: [
      '**/node_modules/**',
      '**/test/integration/soak/**',
    ],
    // Run test files sequentially to prevent concurrent interference.
    // Integration tests share state files (last-results.json, page-state.json,
    // accounts.json) and a single Graph API account with rate limits.
    // NOTE: poolOptions is deprecated in vitest 4 but the v4 replacements
    // (maxWorkers, fileParallelism) hang on Windows. This works reliably.
    pool: 'forks',
    poolOptions: {
      forks: {
        singleFork: true,
      },
    },
    reporters: ['default', 'json'],
    outputFile: {
      json: 'test-results/vitest-report.json',
    },
  },
});
