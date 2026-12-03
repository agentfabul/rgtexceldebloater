import { execFileSync } from 'node:child_process';
import { createRequire } from 'node:module';

/**
 * The API runs the engine in a child process from compiled JavaScript
 * (dist/server/jobs/worker.js), and the UI tests load the compiled browser scripts
 * (dist/browser), so both builds must be fresh.
 */
export default function setup(): void {
  const tsc = createRequire(import.meta.url).resolve('typescript/bin/tsc');
  for (const project of ['tsconfig.build.json', 'tsconfig.web.json']) {
    execFileSync(process.execPath, [tsc, '-p', project], { stdio: 'inherit' });
  }
}
