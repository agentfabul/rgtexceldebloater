import type { RuleOptions } from './rules.js';

export type EnginePhase = 'analyzing' | 'processing' | 'verifying';

export interface ProgressEvent {
  phase: EnginePhase;
  /** 0..1 within the current phase. */
  phaseFraction: number;
  /** 0..1 across the whole run (analysis-only runs report analysis as the whole run). */
  overall: number;
  detail?: string;
}

export interface EngineHooks {
  onProgress?: (event: ProgressEvent) => void;
}

export interface PartSize {
  name: string;
  uncompressedBytes: number;
  compressedBytes: number;
}

export interface SheetAnalysis {
  name: string;
  part: string;
  state: string;
  /** Highest row number declared in the sheet XML. */
  declaredRows: number;
  /** Original <dimension ref>, if any. */
  dimension: string | null;
  rowElements: number;
  /** Last row that holds a value or formula (0 = sheet has no data). */
  lastDataRow: number;
  /** Last column (letters) that holds a value or formula. */
  lastDataColumn: string | null;
  rowsWithData: number;
  valuedCells: number;
  emptyCells: number;
  trailingEmptyRows: number;
  trailingHiddenRows: number;
  /** Empty cells the default rules would remove. */
  removableEmptyCells: number;
  rowsWithSpans: number;
  xmlBytes: number;
  compressedBytes: number;
  hidesUnusedRows: boolean;
  conditionalFormats: number;
  dataValidations: number;
  autoFilterRef: string | null;
}

export interface RangeAtRisk {
  kind: 'definedName' | 'printArea' | 'autoFilter';
  name: string;
  sheet: string;
  ref: string;
  detail: string;
}

export interface WorkbookAnalysis {
  fileBytes: number;
  macroEnabled: boolean;
  totalUncompressedBytes: number;
  sheets: SheetAnalysis[];
  /** Largest zip parts by uncompressed size (top 10). */
  largestParts: PartSize[];
  hasCalcChain: boolean;
  hasThumbnail: boolean;
  /** Ranges that reach beyond the region the default rules keep. Reported, never changed. */
  rangesAtRisk: RangeAtRisk[];
}

export interface SheetResult {
  name: string;
  part: string;
  rowsRemoved: number;
  hiddenRowsKept: number;
  cellsRemoved: number;
  spansRemoved: number;
  rangesTrimmed: number;
  dimensionBefore: string | null;
  dimensionAfter: string | null;
  xmlBytesBefore: number;
  xmlBytesAfter: number;
}

export interface VerificationReport {
  passed: boolean;
  sheetsCompared: number;
  valuedCellsCompared: number;
  partsByteIdentical: number;
  partsModified: string[];
  partsRemoved: string[];
  failures: string[];
}

export interface DebloatResult {
  rules: RuleOptions;
  inputBytes: number;
  outputBytes: number;
  savedBytes: number;
  savedPercent: number;
  sheets: SheetResult[];
  calcChainRemoved: boolean;
  thumbnailRemoved: boolean;
  printerSettingsRemoved: string[];
  namedStylesRemoved: number;
  analysis: WorkbookAnalysis;
  verification: VerificationReport;
  rangesAtRisk: RangeAtRisk[];
  notices: string[];
  durationMs: number;
}
