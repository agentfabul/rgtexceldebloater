import type { Readable } from 'node:stream';
import type { Job, WorkbookExtension } from '../jobs/types.js';

/**
 * Job metadata storage. Phase 2: in memory. Phase 4: Supabase Postgres.
 * Business logic only talks to this interface.
 */
export interface JobRepository {
  create(job: Job): Promise<void>;
  get(id: string): Promise<Job | undefined>;
  /** Applies a partial update and returns the new record, or undefined if the job is gone. */
  update(id: string, patch: Partial<Omit<Job, 'id'>>): Promise<Job | undefined>;
  delete(id: string): Promise<void>;
  /** Jobs whose `expiresAt` is at or before `now`. */
  listExpired(now: Date): Promise<Job[]>;
  count(): Promise<number>;
  listIds(): Promise<string[]>;
}

export interface StoredInput {
  bytes: number;
}

/**
 * Upload and output file storage. Phase 2: a local temp folder. Phase 4: Supabase Storage,
 * where `inputPath`/`outputPath` would stage files in a local working folder for the engine.
 */
export interface FileStore {
  /** Streams an upload into storage. Rejects with UploadTooLargeError past `maxBytes`. */
  saveInput(jobId: string, ext: WorkbookExtension, source: Readable, maxBytes: number): Promise<StoredInput>;
  /** Local path of the stored upload, for the engine to read. */
  inputPath(jobId: string, ext: WorkbookExtension): Promise<string>;
  /** Local path the engine writes the debloated copy to. */
  outputPath(jobId: string, ext: WorkbookExtension): Promise<string>;
  /** Opens the verified output for download. */
  openOutput(jobId: string, ext: WorkbookExtension): Promise<{ stream: Readable; bytes: number }>;
  /** Deletes the output only (before a re-run with different rules). */
  removeOutput(jobId: string, ext: WorkbookExtension): Promise<void>;
  /** Deletes every file of the job. Safe to call more than once. */
  remove(jobId: string): Promise<void>;
  /** Deletes files left behind by an earlier run of the server (crash, kill). */
  removeOrphans(knownIds: ReadonlySet<string>): Promise<number>;
}

export class UploadTooLargeError extends Error {
  constructor(readonly maxBytes: number) {
    super(`The file is larger than the ${Math.round(maxBytes / (1024 * 1024))} MB upload limit.`);
    this.name = 'UploadTooLargeError';
  }
}
