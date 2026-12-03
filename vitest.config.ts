import { defineConfig } from 'vitest/config';

export default defineConfig({
  test: {
    include: ['test/**/*.test.ts'],
    testTimeout: 60_000,
    pool: 'forks',
    // The API tests run the compiled worker (dist/server/jobs/worker.js): build first.
    globalSetup: ['test/setup/build.ts'],
  },
});
