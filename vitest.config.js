import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    // Integration tests share state files (last-results.json, page-state.json,
    // accounts.json) and a single Graph API account with rate limits. Running
    // test files in parallel causes intermittent failures from concurrent writes
    // and API throttling. Sequential execution is more reliable and avoids
    // rate-limit delays, so total wall-clock time is similar.
    fileParallelism: false,
    reporters: ['default', 'json'],
    outputFile: {
      json: 'test-results/vitest-report.json',
    },
  },
});
