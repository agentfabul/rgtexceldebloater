import type { Job } from '../jobs/types.js';
import type { JobRepository } from './types.js';

/** Process-local job store. Jobs do not survive a restart (their files are swept on startup). */
export class MemoryJobRepository implements JobRepository {
  private readonly jobs = new Map<string, Job>();

  async create(job: Job): Promise<void> {
    if (this.jobs.has(job.id)) throw new Error(`Job ${job.id} already exists`);
    this.jobs.set(job.id, structuredClone(job));
  }

  async get(id: string): Promise<Job | undefined> {
    const job = this.jobs.get(id);
    return job ? structuredClone(job) : undefined;
  }

  async update(id: string, patch: Partial<Omit<Job, 'id'>>): Promise<Job | undefined> {
    const job = this.jobs.get(id);
    if (!job) return undefined;
    const next: Job = { ...job, ...structuredClone(patch), id, updatedAt: new Date().toISOString() };
    this.jobs.set(id, next);
    return structuredClone(next);
  }

  async delete(id: string): Promise<void> {
    this.jobs.delete(id);
  }

  async listExpired(now: Date): Promise<Job[]> {
    const t = now.getTime();
    return [...this.jobs.values()]
      .filter((j) => j.expiresAt !== null && Date.parse(j.expiresAt) <= t)
      .map((j) => structuredClone(j));
  }

  async count(): Promise<number> {
    return this.jobs.size;
  }

  async listIds(): Promise<string[]> {
    return [...this.jobs.keys()];
  }
}
