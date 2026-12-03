/**
 * Processing child process. Receives one WorkerTask over IPC, runs the engine, reports
 * progress and the outcome, then exits. Running in a separate process keeps the API
 * responsive, contains out-of-memory crashes, and lets a cancel release every file handle.
 */
import { DebloatError, analyzeWorkbook, debloatWorkbook, type EngineHooks } from '../../engine/index.js';
import type { WorkerMessage, WorkerTask } from './protocol.js';

function send(message: WorkerMessage): Promise<void> {
  return new Promise((resolve, reject) => {
    if (!process.send) {
      reject(new Error('worker must be started with an IPC channel'));
      return;
    }
    process.send(message, undefined, {}, (err) => (err ? reject(err) : resolve()));
  });
}

async function run(task: WorkerTask): Promise<WorkerMessage> {
  // A lost progress message is harmless (the parent only shows a percentage), so it is ignored.
  const hooks: EngineHooks = { onProgress: (event) => send({ type: 'progress', event }).catch(() => undefined) };
  try {
    if (task.kind === 'analyze') {
      return { type: 'analysis', analysis: await analyzeWorkbook(task.inputPath, hooks) };
    }
    return { type: 'result', result: await debloatWorkbook(task.inputPath, task.outputPath, task.rules, hooks) };
  } catch (err) {
    if (err instanceof DebloatError) return { type: 'error', error: { code: err.code, message: err.message } };
    console.error('[worker] unexpected error:', err);
    return { type: 'error', error: { code: 'INTERNAL_ERROR', message: 'Unexpected error while processing the workbook.' } };
  }
}

process.once('message', (task: WorkerTask) => {
  void run(task)
    .then(send)
    .then(
      () => process.exit(0),
      (err: unknown) => {
        console.error('[worker] could not report the outcome:', err);
        process.exit(1);
      },
    );
});
