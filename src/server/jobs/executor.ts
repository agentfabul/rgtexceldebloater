import { fork, type ChildProcess } from 'node:child_process';
import type { ProgressEvent } from '../../engine/index.js';
import type { TaskOutcome, WorkerMessage, WorkerTask } from './protocol.js';

export interface TaskHandle {
  /** Settles once the task's process has fully exited, so its files are closed. Never rejects. */
  readonly outcome: Promise<TaskOutcome>;
  /** Stops the task and waits for its process to exit. */
  cancel(): Promise<void>;
}

/** Runs engine tasks off the API's event loop. */
export interface TaskExecutor {
  start(task: WorkerTask, onProgress: (event: ProgressEvent) => void): TaskHandle;
}

export interface ChildProcessExecutorOptions {
  /** Absolute path of the compiled worker script (dist/server/jobs/worker.js). */
  workerScript: string;
  timeoutMs: number;
  maxMemoryMb: number;
}

const failure = (code: string, message: string): TaskOutcome => ({ kind: 'error', error: { code, message } });

/** One child process per task: a crash, timeout or cancel never affects the API process. */
export class ChildProcessExecutor implements TaskExecutor {
  constructor(private readonly options: ChildProcessExecutorOptions) {}

  start(task: WorkerTask, onProgress: (event: ProgressEvent) => void): TaskHandle {
    const child = fork(this.options.workerScript, [], {
      serialization: 'advanced',
      execArgv: [`--max-old-space-size=${this.options.maxMemoryMb}`],
      stdio: ['ignore', 'inherit', 'inherit', 'ipc'],
    });
    let reported: TaskOutcome | undefined;
    let stopReason: TaskOutcome | undefined;

    child.on('message', (msg: WorkerMessage) => {
      if (msg.type === 'progress') onProgress(msg.event);
      else if (msg.type === 'analysis') reported = { kind: 'analysis', analysis: msg.analysis };
      else if (msg.type === 'result') reported = { kind: 'result', result: msg.result };
      else reported = { kind: 'error', error: msg.error };
    });

    const exited = waitForExit(child);
    const timer = setTimeout(() => {
      stopReason = failure('TIMEOUT', `Processing took longer than ${Math.round(this.options.timeoutMs / 60000)} minutes and was stopped.`);
      child.kill();
    }, this.options.timeoutMs);
    timer.unref();

    const outcome = exited.then((spawnError) => {
      clearTimeout(timer);
      if (stopReason) return stopReason;
      if (reported) return reported;
      if (spawnError) return failure('INTERNAL_ERROR', 'Could not start the processing worker.');
      return failure('WORKER_CRASHED', 'Processing stopped unexpectedly (the file may be too large for the memory limit).');
    });

    child.send(task);

    return {
      outcome,
      cancel: async () => {
        stopReason ??= failure('CANCELLED', 'The job was cancelled.');
        if (child.exitCode === null && child.signalCode === null) child.kill();
        await outcome;
      },
    };
  }
}

/**
 * Resolves when the process has exited and its IPC channel is drained ('close', not 'exit':
 * 'exit' can fire before the last message is delivered). Resolves with the error if the
 * process never started.
 */
function waitForExit(child: ChildProcess): Promise<Error | undefined> {
  return new Promise((resolve) => {
    let spawnError: Error | undefined;
    child.once('error', (err) => {
      spawnError = err;
      if (child.pid === undefined) resolve(err);
    });
    child.once('close', () => resolve(spawnError));
  });
}
