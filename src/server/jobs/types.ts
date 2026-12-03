import type { RuleOptions, WorkbookAnalysis } from '../../engine/index.js';
import type { JobError, JobResult, JobStage, JobStatus } from '../../shared/apiTypes.js';

export type { JobError, JobResult, JobStage, JobStatus };

/** `analyzed`, `done` and `failed` are resting states that expire after the configured TTL. */
export const RESTING_STATUSES: readonly JobStatus[] = ['analyzed', 'done', 'failed'];

export type WorkbookExtension = '.xlsx' | '.xlsm';

export interface Job {
  id: string;
  /** Sanitised original file name (display and download name only, never a path). */
  originalName: string;
  extension: WorkbookExtension;
  inputBytes: number;
  status: JobStatus;
  stage: JobStage;
  /** 0..100 within the current stage. */
  progress: number;
  rules: RuleOptions | null;
  analysis: WorkbookAnalysis | null;
  result: JobResult | null;
  error: JobError | null;
  createdAt: string;
  updatedAt: string;
  /** When the job and its files are deleted; null while work is queued or running. */
  expiresAt: string | null;
}
