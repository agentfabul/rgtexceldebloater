import { defineConfig } from 'vitest/config';

/** Browser tests: `npm run test:e2e`. Drives the installed Microsoft Edge (no browser download). */
export default defineConfig({
  test: {
    include: ['test/e2e/**/*.e2e.ts'],
    testTimeout: 120_000,
    hookTimeout: 60_000,
    pool: 'forks',
    globalSetup: ['test/setup/build.ts'],
  },
});
