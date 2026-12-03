/** Turns API data into what the screens show. Pure functions (no DOM), unit-tested under Node. */
import type { JobStatusView, SheetAnalysis, SheetResult, WorkbookAnalysis } from '../shared/apiTypes.js';

export const ACCEPTED_EXTENSIONS = ['.xlsx', '.xlsm'] as const;

/** Client-side pre-check before uploading; the server checks again. Returns an error message or null. */
export function checkFile(name: string, size: number, maxBytes: number): string | null {
  const ext = name.slice(name.lastIndexOf('.')).toLowerCase();
  if (ext === '.xls') return 'Legacy .xls files are not supported. Open the file in Excel and save it as .xlsx first.';
  if (ext === '.xlsb') return 'Binary .xlsb files are not supported. Open the file in Excel and save it as .xlsx first.';
  if (!(ACCEPTED_EXTENSIONS as readonly string[]).includes(ext)) return `"${name}" is not an Excel workbook. Choose a .xlsx or .xlsm file.`;
  if (size === 0) return 'This file is empty.';
  if (size > maxBytes) return `This file is larger than the ${Math.round(maxBytes / (1024 * 1024))} MB limit.`;
  return null;
}

/**
 * A sheet is "bloated" when it declares far more rows than hold data (what the user sees as
 * Excel's scroll range), keeps many empty rows below the data, or carries many removable empty cells.
 */
export function isBloated(sheet: SheetAnalysis): boolean {
  return sheet.declaredRows - sheet.lastDataRow > 1000 || sheet.trailingEmptyRows > 1000 || sheet.removableEmptyCells > 10_000;
}

export interface PartRow {
  name: string;
  label: string;
  uncompressedBytes: number;
  compressedBytes: number;
  /** Share of the workbook's total uncompressed size, 0..1. */
  share: number;
}

const KNOWN_PARTS: Record<string, string> = {
  'xl/sharedStrings.xml': 'Shared text (all text cells)',
  'xl/styles.xml': 'Cell styles and formats',
  'xl/workbook.xml': 'Workbook structure',
  'xl/calcChain.xml': 'Calculation chain (cache)',
  'xl/vbaProject.bin': 'Macros',
  'docProps/thumbnail.jpeg': 'Preview thumbnail',
};

/** Names zip parts in words a user recognises ("Sheet2 (sheet data)"). */
export function describeParts(analysis: WorkbookAnalysis): PartRow[] {
  const sheetByPart = new Map(analysis.sheets.map((s) => [s.part, s.name]));
  const total = analysis.totalUncompressedBytes || 1;
  return analysis.largestParts.map((p) => {
    const sheet = sheetByPart.get(p.name);
    let label = sheet ? `${sheet} (sheet data)` : KNOWN_PARTS[p.name];
    if (!label) {
      if (p.name.startsWith('xl/pivotCache/')) label = 'Pivot table cache';
      else if (p.name.startsWith('xl/media/')) label = 'Image';
      else if (p.name.startsWith('xl/drawings/')) label = 'Drawing';
      else if (p.name.startsWith('xl/charts/')) label = 'Chart';
      else if (p.name.startsWith('xl/printerSettings/')) label = 'Printer settings';
      else label = p.name;
    }
    return { name: p.name, label, uncompressedBytes: p.uncompressedBytes, compressedBytes: p.compressedBytes, share: p.uncompressedBytes / total };
  });
}

export interface VisibleParts {
  shown: PartRow[];
  hiddenCount: number;
  hiddenShare: number;
}

/**
 * The parts worth showing: those holding at least 1% of the workbook (at least 3, at most 10).
 * Ten 4 KB sheets tell the user nothing about why the file is big.
 */
export function visibleParts(rows: PartRow[], minShare = 0.01): VisibleParts {
  const shown = rows.filter((p, i) => i < 3 || p.share >= minShare).slice(0, 10);
  const hidden = rows.slice(shown.length);
  return { shown, hiddenCount: hidden.length, hiddenShare: hidden.reduce((n, p) => n + p.share, 0) };
}

export interface AnalysisSummary {
  sheetCount: number;
  bloatedSheets: number;
  trailingRows: number;
  removableCells: number;
}

export function summarizeAnalysis(analysis: WorkbookAnalysis): AnalysisSummary {
  return {
    sheetCount: analysis.sheets.length,
    bloatedSheets: analysis.sheets.filter(isBloated).length,
    trailingRows: analysis.sheets.reduce((n, s) => n + s.trailingEmptyRows, 0),
    removableCells: analysis.sheets.reduce((n, s) => n + s.removableEmptyCells, 0),
  };
}

export function sheetChanged(s: SheetResult): boolean {
  return s.rowsRemoved > 0 || s.cellsRemoved > 0 || s.spansRemoved > 0 || s.rangesTrimmed > 0 || s.dimensionBefore !== s.dimensionAfter;
}

/** What the working screen says for each status. */
export function workingStep(job: Pick<JobStatusView, 'status' | 'stage'>): { title: string; step: string } {
  if (job.stage === 'analysis') {
    return job.status === 'queued'
      ? { title: 'Analysing your file', step: 'Waiting for a free slot…' }
      : { title: 'Analysing your file', step: 'Reading every sheet (nothing is changed yet)' };
  }
  if (job.status === 'queued') return { title: 'Debloating', step: 'Waiting for a free slot…' };
  if (job.status === 'verifying') return { title: 'Debloating', step: 'Checking that every value and formula is identical' };
  return { title: 'Debloating', step: 'Writing the smaller copy' };
}

/** Friendly explanation for API error codes, shown under the server's message. */
export function errorHelp(code: string): string {
  switch (code) {
    case 'PASSWORD_PROTECTED':
      return 'In Excel, open the file, go to File > Info > Protect Workbook > Encrypt with Password, clear the password, save, and upload it again.';
    case 'CORRUPT_FILE':
      return 'Try opening the file in Excel. If it opens, save a fresh copy with File > Save As and upload that copy.';
    case 'UNSUPPORTED_FORMAT':
      return 'Only .xlsx and .xlsm workbooks are supported. Open the file in Excel and save it as .xlsx.';
    case 'INTEGRITY_FAILED':
      return 'The cleaned copy did not match your original exactly, so it was deleted and not offered for download. Your original file is unchanged. Try again with fewer clean-ups selected.';
    case 'FILE_TOO_LARGE':
      return 'Remove unneeded sheets or data in Excel first, or ask the administrator to raise the upload limit.';
    case 'TIMEOUT':
    case 'WORKER_CRASHED':
      return 'The file may be too large to process. Try again later, or remove unneeded sheets first.';
    case 'SERVER_BUSY':
      return 'Wait a few minutes and try again.';
    case 'JOB_NOT_FOUND':
      return 'Temporary files are deleted a while after processing. Open the file again.';
    default:
      return 'Try again. If the problem keeps happening, the file may not be a valid workbook.';
  }
}
