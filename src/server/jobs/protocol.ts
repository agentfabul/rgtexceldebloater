import type { DebloatResult, ProgressEvent, RuleOptions, WorkbookAnalysis } from '../../engine/index.js';
import type { JobError } from './types.js';

/** Parent -> child: the single task a processing child runs before it exits. */
export type WorkerTask =
  | { kind: 'analyze'; inputPath: string }
  | { kind: 'debloat'; inputPath: string; outputPath: string; rules: RuleOptions };

/** Child -> parent. */
export type WorkerMessage =
  | { type: 'progress'; event: ProgressEvent }
  | { type: 'analysis'; analysis: WorkbookAnalysis }
  | { type: 'result'; result: DebloatResult }
  | { type: 'error'; error: JobError };

export type TaskOutcome =
  | { kind: 'analysis'; analysis: WorkbookAnalysis }
  | { kind: 'result'; result: DebloatResult }
  | { kind: 'error'; error: JobError };
