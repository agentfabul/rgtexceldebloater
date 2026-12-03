import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';

export interface ServerConfig {
  host: string;
  port: number;
  maxUploadBytes: number;
  jobTtlMs: number;
  jobTimeoutMs: number;
  concurrency: number;
  maxJobs: number;
  workerMaxMemoryMb: number;
  dataDir: string;
}

const MB = 1024 * 1024;
const MINUTE = 60_000;

function positiveInt(env: NodeJS.ProcessEnv, name: string, fallback: number): number {
  const raw = env[name];
  if (raw === undefined || raw.trim() === '') return fallback;
  const value = Number(raw);
  if (!Number.isInteger(value) || value <= 0) throw new Error(`${name} must be a positive whole number (got "${raw}").`);
  return value;
}

/** Reads settings from environment variables; every one has a working local default. */
export function loadConfig(env: NodeJS.ProcessEnv = process.env): ServerConfig {
  return {
    host: env.HOST?.trim() || '127.0.0.1',
    port: positiveInt(env, 'PORT', 3000),
    maxUploadBytes: positiveInt(env, 'MAX_UPLOAD_MB', 500) * MB,
    jobTtlMs: positiveInt(env, 'JOB_TTL_MINUTES', 30) * MINUTE,
    jobTimeoutMs: positiveInt(env, 'JOB_TIMEOUT_MINUTES', 15) * MINUTE,
    concurrency: positiveInt(env, 'MAX_CONCURRENT_JOBS', 2),
    maxJobs: positiveInt(env, 'MAX_JOBS', 50),
    workerMaxMemoryMb: positiveInt(env, 'WORKER_MAX_MEMORY_MB', 1024),
    dataDir: resolve(env.DATA_DIR?.trim() || join(tmpdir(), 'excel-debloater')),
  };
}
