import { createReadStream, createWriteStream } from 'node:fs';
import { mkdir, readdir, rm, stat } from 'node:fs/promises';
import { join } from 'node:path';
import { Transform, type Readable } from 'node:stream';
import { pipeline } from 'node:stream/promises';
import type { WorkbookExtension } from '../jobs/types.js';
import { isJobId } from '../jobs/ids.js';
import { UploadTooLargeError, type FileStore, type StoredInput } from './types.js';

/**
 * Stores each job in its own folder: `<root>/<jobId>/input.xlsx` and `output.xlsx`.
 * File names are generated; the user's file name never reaches the file system.
 */
export class TempFileStore implements FileStore {
  constructor(private readonly root: string) {}

  async init(): Promise<void> {
    await mkdir(this.root, { recursive: true });
  }

  private dir(jobId: string): string {
    if (!isJobId(jobId)) throw new Error('Invalid job id');
    return join(this.root, jobId);
  }

  async saveInput(jobId: string, ext: WorkbookExtension, source: Readable, maxBytes: number): Promise<StoredInput> {
    const dir = this.dir(jobId);
    await mkdir(dir, { recursive: true });
    let bytes = 0;
    // Past the limit, chunks are dropped rather than erroring, so the source is still read to
    // its end and the request can be answered with a clean 413.
    const limiter = new Transform({
      transform(chunk: Buffer, _enc, done) {
        bytes += chunk.length;
        done(null, bytes > maxBytes ? undefined : chunk);
      },
    });
    try {
      await pipeline(source, limiter, createWriteStream(join(dir, `input${ext}`), { flags: 'wx' }));
      if (bytes > maxBytes) throw new UploadTooLargeError(maxBytes);
    } catch (err) {
      await this.remove(jobId);
      throw err;
    }
    return { bytes };
  }

  async inputPath(jobId: string, ext: WorkbookExtension): Promise<string> {
    return join(this.dir(jobId), `input${ext}`);
  }

  async outputPath(jobId: string, ext: WorkbookExtension): Promise<string> {
    return join(this.dir(jobId), `output${ext}`);
  }

  async openOutput(jobId: string, ext: WorkbookExtension): Promise<{ stream: Readable; bytes: number }> {
    const path = await this.outputPath(jobId, ext);
    const { size } = await stat(path);
    return { stream: createReadStream(path), bytes: size };
  }

  async removeOutput(jobId: string, ext: WorkbookExtension): Promise<void> {
    await rm(await this.outputPath(jobId, ext), { force: true });
  }

  async remove(jobId: string): Promise<void> {
    await rm(this.dir(jobId), { recursive: true, force: true, maxRetries: 5, retryDelay: 200 });
  }

  async removeOrphans(knownIds: ReadonlySet<string>): Promise<number> {
    let removed = 0;
    for (const entry of await readdir(this.root, { withFileTypes: true })) {
      // Only touch folders this store created (UUID names), never anything else in the root.
      if (!entry.isDirectory() || !isJobId(entry.name) || knownIds.has(entry.name)) continue;
      await this.remove(entry.name);
      removed++;
    }
    return removed;
  }
}
