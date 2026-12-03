#!/usr/bin/env node
/** Starts the Excel Debloater web app and API: `npm start` (after `npm run build`). */
import { loadConfig } from './config.js';
import { startServer } from './start.js';

async function main(): Promise<void> {
  const config = loadConfig();
  const running = await startServer({ config });
  console.log(`Excel Debloater is running: open ${running.url} in your browser`);
  console.log(`Temp files: ${config.dataDir} (kept ${config.jobTtlMs / 60_000} min after a job finishes)`);

  let stopping = false;
  const stop = (signal: string): void => {
    if (stopping) return;
    stopping = true;
    console.log(`${signal} received: stopping jobs and deleting temp files...`);
    void running.stop().finally(() => process.exit(0));
  };
  process.on('SIGINT', () => stop('SIGINT'));
  process.on('SIGTERM', () => stop('SIGTERM'));
}

main().catch((err: unknown) => {
  console.error(err instanceof Error ? err.message : err);
  process.exit(1);
});
