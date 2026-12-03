/**
 * The HTTP contract shared by the server (src/server) and the browser UI (src/web).
 * Type-only, and it imports only the engine's pure type modules, so it compiles for both.
 */
import type { RuleInfo, RuleOptions } from '../engine/rules.js';
import type { DebloatResult, WorkbookAnalysis } from '../engine/types.js';

export type { RuleId, RuleInfo, RuleOptions } from '../engine/rules.js';
export type {
  DebloatResult,
  PartSize,
  RangeAtRisk,
  SheetAnalysis,
  SheetResult,
  VerificationReport,
  WorkbookAnalysis,
} from '../engine/types.js';

/**
 * upload -> queued -> analyzing -> analyzed            (waits for the user's rule choices)
 * POST /debloat -> queued -> processing -> verifying -> done
 * Any step can end in `failed`.
 */
export type JobStatus = 'queued' | 'analyzing' | 'analyzed' | 'processing' | 'verifying' | 'done' | 'failed';
export type JobStage = 'analysis' | 'debloat';

export interface JobError {
  code: string;
  message: string;
}

/** Debloat result as reported on a job; the analysis has its own endpoint. */
export type JobResult = Omit<DebloatResult, 'analysis'>;

/** GET /api/jobs/:id */
export interface JobStatusView {
  id: string;
  status: JobStatus;
  stage: JobStage;
  /** 0..100 within the current stage. */
  progress: number;
  fileName: string;
  inputBytes: number;
  rules: RuleOptions | null;
  createdAt: string;
  updatedAt: string;
  expiresAt: string | null;
  error?: JobError;
  result?: JobResult;
}

/** POST /api/jobs and POST /api/jobs/:id/debloat */
export interface JobRef {
  jobId: string;
}

/** GET /api/rules */
export interface RulesResponse {
  data: RuleInfo[];
}

/** GET /api/config: limits the UI shows before an upload. */
export interface ConfigView {
  maxUploadBytes: number;
  jobTtlMinutes: number;
  /** True inside the desktop app: files never leave the computer, wording changes accordingly. */
  desktop: boolean;
}

export interface ApiErrorBody {
  error: { code: string; message: string; details?: unknown };
}

export type AnalysisView = WorkbookAnalysis;
