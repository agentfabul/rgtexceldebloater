import { mkdtempSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import request from 'supertest';
import type { ProgressEvent } from '../../src/engine/index.js';
import { createApp } from '../../src/server/http/app.js';
import { ChildProcessExecutor, type TaskExecutor, type TaskHandle } from '../../src/server/jobs/executor.js';
import type { TaskOutcome, WorkerTask } from '../../src/server/jobs/protocol.js';
import { JobService, type JobServiceOptions } from '../../src/server/jobs/service.js';
import type { JobStatus } from '../../src/server/jobs/types.js';
import { MemoryJobRepository } from '../../src/server/persistence/memoryJobRepository.js';
import { TempFileStore } from '../../src/server/persistence/tempFileStore.js';

export const WORKER_SCRIPT = resolve('dist/server/jobs/worker.js');

export function realExecutor(overrides: Partial<{ timeoutMs: number; maxMemoryMb: number }> = {}): ChildProcessExecutor {
  return new ChildProcessExecutor({ workerScript: WORKER_SCRIPT, timeoutMs: 120_000, maxMemoryMb: 1024, ...overrides });
}

export interface Harness {
  app: ReturnType<typeof createApp>;
  service: JobService;
  repo: MemoryJobRepository;
  files: TempFileStore;
  dataDir: string;
  cleanup(): Promise<void>;
}

export async function createHarness(
  options: Partial<Omit<JobServiceOptions, 'repo' | 'files'>> = {},
): Promise<Harness> {
  const dataDir = mkdtempSync(join(tmpdir(), 'debloat-api-'));
  const repo = new MemoryJobRepository();
  const files = new TempFileStore(dataDir);
  await files.init();
  const service = new JobService({
    repo,
    files,
    executor: options.executor ?? realExecutor(),
    maxUploadBytes: options.maxUploadBytes ?? 50 * 1024 * 1024,
    ttlMs: options.ttlMs ?? 30 * 60_000,
    concurrency: options.concurrency ?? 2,
    maxJobs: options.maxJobs ?? 50,
    ...(options.now ? { now: options.now } : {}),
  });
  await service.init();
  const app = createApp({
    service,
    maxUploadBytes: options.maxUploadBytes ?? 50 * 1024 * 1024,
    jobTtlMs: options.ttlMs ?? 30 * 60_000,
    web: { staticDir: resolve('web'), scriptDir: resolve('dist/browser') },
  });
  return {
    app,
    service,
    repo,
    files,
    dataDir,
    async cleanup() {
      await service.shutdown();
      rmSync(dataDir, { recursive: true, force: true });
    },
  };
}

export async function upload(app: Harness['app'], name: string, data: Uint8Array) {
  return request(app).post('/api/jobs').attach('file', Buffer.from(data), name);
}

/** Polls GET /api/jobs/:id until the status is one of `wanted`. */
export async function waitForStatus(app: Harness['app'], id: string, wanted: JobStatus[], timeoutMs = 30_000) {
  const deadline = Date.now() + timeoutMs;
  for (;;) {
    const res = await request(app).get(`/api/jobs/${id}`);
    if (wanted.includes(res.body.status as JobStatus)) return res;
    if (Date.now() > deadline) throw new Error(`job ${id} still ${res.body.status} after ${timeoutMs} ms: ${JSON.stringify(res.body)}`);
    await new Promise((r) => setTimeout(r, 50));
  }
}

/** Binary-safe supertest response parser (at parse time the response is still the raw stream). */
export function binaryParser(res: request.Response, callback: (err: Error | null, body: Buffer) => void): void {
  const stream = res as unknown as NodeJS.ReadableStream;
  const chunks: Buffer[] = [];
  stream.on('data', (c: Buffer) => chunks.push(c));
  stream.on('end', () => callback(null, Buffer.concat(chunks)));
  stream.on('error', (err: Error) => callback(err, Buffer.alloc(0)));
}

/** A task executor the test controls: each started task waits until the test settles it. */
export class FakeExecutor implements TaskExecutor {
  readonly started: { task: WorkerTask; progress: (e: ProgressEvent) => void; finish: (o: TaskOutcome) => void; cancelled: boolean }[] = [];

  start(task: WorkerTask, onProgress: (event: ProgressEvent) => void): TaskHandle {
    let finish!: (o: TaskOutcome) => void;
    const outcome = new Promise<TaskOutcome>((r) => (finish = r));
    const entry = { task, progress: onProgress, finish, cancelled: false };
    this.started.push(entry);
    return {
      outcome,
      cancel: async () => {
        entry.cancelled = true;
        finish({ kind: 'error', error: { code: 'CANCELLED', message: 'cancelled' } });
        await outcome;
      },
    };
  }

  get last() {
    const e = this.started.at(-1);
    if (!e) throw new Error('no task started');
    return e;
  }
}

/** Waits until `check` passes (for state changed by background work). */
export async function eventually(check: () => boolean | Promise<boolean>, timeoutMs = 5_000): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  while (!(await check())) {
    if (Date.now() > deadline) throw new Error('condition not met in time');
    await new Promise((r) => setTimeout(r, 10));
  }
}
