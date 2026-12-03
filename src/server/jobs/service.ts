import { extname } from 'node:path';
import type { Readable } from 'node:stream';
import {
  assertSupportedExtension,
  assertWorkbookSignature,
  resolveRules,
  type ProgressEvent,
  type RuleOptions,
} from '../../engine/index.js';
import { AppError, jobNotFound } from '../errors.js';
import type { FileStore, JobRepository } from '../persistence/types.js';
import type { TaskExecutor, TaskHandle } from './executor.js';
import { newJobId } from './ids.js';
import { CONTENT_TYPES, debloatedFileName, sanitizeFileName } from './naming.js';
import type { TaskOutcome, WorkerTask } from './protocol.js';
import { RESTING_STATUSES, type Job, type JobStatus, type WorkbookExtension } from './types.js';

export interface JobServiceOptions {
  repo: JobRepository;
  files: FileStore;
  executor: TaskExecutor;
  maxUploadBytes: number;
  /** How long a finished job and its files are kept. */
  ttlMs: number;
  /** Jobs processed at the same time; the rest wait in a FIFO queue. */
  concurrency: number;
  /** Jobs kept at once (any status); further uploads get 503. Bounds disk use. */
  maxJobs: number;
  now?: () => Date;
}

export interface Download {
  stream: Readable;
  bytes: number;
  fileName: string;
  contentType: string;
}

interface Running {
  handle: TaskHandle;
  /** Settles when the task has ended and its final state is stored. */
  done: Promise<void>;
}

/** Job lifecycle, queueing and cleanup. Knows nothing about HTTP. */
export class JobService {
  private readonly queue: string[] = [];
  private readonly running = new Map<string, Running>();
  private sweepTimer: NodeJS.Timeout | undefined;
  private readonly now: () => Date;

  constructor(private readonly opts: JobServiceOptions) {
    this.now = opts.now ?? (() => new Date());
  }

  /** Removes files left by an earlier server run. */
  async init(): Promise<void> {
    const removed = await this.opts.files.removeOrphans(new Set(await this.opts.repo.listIds()));
    if (removed > 0) console.log(`Removed ${removed} leftover job folder(s) from an earlier run.`);
  }

  // ---- commands -------------------------------------------------------------

  /**
   * Stores an upload and queues its analysis. The extension is checked before any byte
   * is read; the file signature (zip / encrypted / legacy .xls) right after it is stored.
   * If this throws before consuming `source`, the caller must drain it.
   */
  async createFromUpload(rawName: string, source: Readable): Promise<Job> {
    const originalName = sanitizeFileName(rawName);
    assertSupportedExtension(originalName);
    const extension = extname(originalName).toLowerCase() as WorkbookExtension;
    if ((await this.opts.repo.count()) >= this.opts.maxJobs) {
      throw new AppError(503, 'SERVER_BUSY', 'Too many files are being processed right now. Try again in a few minutes.');
    }

    const id = newJobId();
    const { bytes } = await this.opts.files.saveInput(id, extension, source, this.opts.maxUploadBytes);
    try {
      await assertWorkbookSignature(await this.opts.files.inputPath(id, extension));
    } catch (err) {
      await this.opts.files.remove(id);
      throw err;
    }

    const at = this.now().toISOString();
    const job: Job = {
      id,
      originalName,
      extension,
      inputBytes: bytes,
      status: 'queued',
      stage: 'analysis',
      progress: 0,
      rules: null,
      analysis: null,
      result: null,
      error: null,
      createdAt: at,
      updatedAt: at,
      expiresAt: null,
    };
    await this.opts.repo.create(job);
    this.enqueue(id);
    return job;
  }

  /** Queues a debloat run with the user's rule choices. Allowed once analysis succeeded. */
  async startDebloat(id: string, rules: Partial<RuleOptions> | undefined): Promise<Job> {
    const job = await this.require(id);
    if (this.isBusy(job)) throw new AppError(409, 'JOB_BUSY', `The job is still ${job.status}. Wait until it finishes.`);
    if (!job.analysis) throw new AppError(409, 'JOB_NOT_READY', 'The file could not be analysed, so it cannot be debloated.');

    await this.opts.files.removeOutput(id, job.extension);
    const updated = await this.opts.repo.update(id, {
      status: 'queued',
      stage: 'debloat',
      progress: 0,
      rules: resolveRules(rules),
      result: null,
      error: null,
      expiresAt: null,
    });
    if (!updated) throw jobNotFound();
    this.enqueue(id);
    return updated;
  }

  async get(id: string): Promise<Job> {
    return this.require(id);
  }

  /** Only a job that passed verification can be downloaded. */
  async openDownload(id: string): Promise<Download> {
    const job = await this.require(id);
    if (job.status !== 'done' || !job.result?.verification.passed) {
      throw new AppError(409, 'JOB_NOT_READY', `The debloated file is not available (status: ${job.status}).`);
    }
    const { stream, bytes } = await this.opts.files.openOutput(id, job.extension);
    return { stream, bytes, fileName: debloatedFileName(job.originalName, job.extension), contentType: CONTENT_TYPES[job.extension] };
  }

  /** Cancels any running work, then deletes the job and all its files. */
  async delete(id: string): Promise<void> {
    await this.require(id);
    await this.remove(id);
  }

  // ---- cleanup --------------------------------------------------------------

  /** Deletes jobs whose retention period has passed. Returns how many were deleted. */
  async sweepExpired(): Promise<number> {
    const expired = await this.opts.repo.listExpired(this.now());
    let removed = 0;
    for (const job of expired) {
      if (this.running.has(job.id)) continue;
      try {
        await this.remove(job.id);
        removed++;
      } catch (err) {
        console.error(`Could not delete expired job ${job.id}:`, err);
      }
    }
    return removed;
  }

  startCleanup(intervalMs: number): void {
    this.stopCleanup();
    this.sweepTimer = setInterval(() => void this.sweepExpired(), intervalMs);
    this.sweepTimer.unref();
  }

  stopCleanup(): void {
    if (this.sweepTimer) clearInterval(this.sweepTimer);
    this.sweepTimer = undefined;
  }

  /** Stops all work and deletes every job's files (the in-memory job list does not survive anyway). */
  async shutdown(): Promise<void> {
    this.stopCleanup();
    this.queue.length = 0;
    for (const id of await this.opts.repo.listIds()) {
      await this.remove(id).catch((err: unknown) => console.error(`Could not delete job ${id} on shutdown:`, err));
    }
  }

  // ---- internals ------------------------------------------------------------

  private async require(id: string): Promise<Job> {
    const job = await this.opts.repo.get(id);
    if (!job) throw jobNotFound();
    return job;
  }

  private isBusy(job: Job): boolean {
    return !RESTING_STATUSES.includes(job.status) || this.running.has(job.id) || this.queue.includes(job.id);
  }

  private async remove(id: string): Promise<void> {
    const queued = this.queue.indexOf(id);
    if (queued >= 0) this.queue.splice(queued, 1);
    const run = this.running.get(id);
    if (run) {
      await run.handle.cancel(); // waits for the process to exit, so its files are closed
      await run.done.catch(() => undefined);
    }
    await this.opts.repo.delete(id);
    await this.opts.files.remove(id);
  }

  private enqueue(id: string): void {
    this.queue.push(id);
    this.pump();
  }

  private pump(): void {
    while (this.running.size < this.opts.concurrency && this.queue.length > 0) {
      const id = this.queue.shift() as string;
      void this.run(id).catch((err: unknown) => console.error(`Job ${id} failed unexpectedly:`, err));
    }
  }

  private async run(id: string): Promise<void> {
    const job = await this.opts.repo.get(id);
    if (!job) return this.pump();

    const task = await this.taskFor(job);
    let lastStatus: JobStatus = job.stage === 'analysis' ? 'analyzing' : 'processing';
    let lastProgress = 0;
    // Repository writes are chained so a late progress update can never overwrite the final state.
    let writes: Promise<unknown> = this.opts.repo.update(id, { status: lastStatus, progress: 0 });
    const onProgress = (event: ProgressEvent): void => {
      const status = statusForPhase(job.stage, event);
      const progress = Math.floor(event.overall * 100);
      if (status === lastStatus && progress === lastProgress) return;
      lastStatus = status;
      lastProgress = progress;
      writes = writes.then(() => this.opts.repo.update(id, { status, progress }));
    };

    const handle = this.opts.executor.start(task, onProgress);
    const done = (async () => {
      const outcome = await handle.outcome;
      await writes;
      if (outcome.kind === 'error' && outcome.error.code === 'CANCELLED') return; // being deleted
      await this.applyOutcome(job, outcome);
    })();
    this.running.set(id, { handle, done });
    try {
      await done;
    } finally {
      this.running.delete(id);
      this.pump();
    }
  }

  private async taskFor(job: Job): Promise<WorkerTask> {
    const inputPath = await this.opts.files.inputPath(job.id, job.extension);
    if (job.stage === 'analysis') return { kind: 'analyze', inputPath };
    const outputPath = await this.opts.files.outputPath(job.id, job.extension);
    return { kind: 'debloat', inputPath, outputPath, rules: job.rules ?? resolveRules(undefined) };
  }

  private async applyOutcome(job: Job, outcome: TaskOutcome): Promise<void> {
    const expiresAt = new Date(this.now().getTime() + this.opts.ttlMs).toISOString();
    if (outcome.kind === 'analysis') {
      await this.opts.repo.update(job.id, { status: 'analyzed', progress: 100, analysis: outcome.analysis, expiresAt });
    } else if (outcome.kind === 'result') {
      const { analysis: _analysis, ...result } = outcome.result;
      await this.opts.repo.update(job.id, { status: 'done', progress: 100, result, expiresAt });
    } else {
      // The engine deletes a failed output itself; this also covers a crashed or timed-out process.
      if (job.stage === 'debloat') await this.opts.files.removeOutput(job.id, job.extension);
      await this.opts.repo.update(job.id, { status: 'failed', error: outcome.error, expiresAt });
    }
  }
}

function statusForPhase(stage: Job['stage'], event: ProgressEvent): JobStatus {
  if (stage === 'analysis') return 'analyzing';
  return event.phase === 'verifying' ? 'verifying' : 'processing';
}

