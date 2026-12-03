import type { RuleOptions } from '../rules.js';
import { MAX_COLS, formatRange, type ClampBox, type RangeRef } from '../xml/refs.js';
import type { SheetScan } from './analyze.js';

export interface SheetPlan {
  /** Rows with a higher index are trimmed (Infinity = keep all). */
  rowLimit: number;
  /** Empty cells with a higher column index are removed (Infinity = keep all). */
  colLimit: number;
  /** Keep hidden trailing rows (without cells) so they stay hidden. */
  keepTrailingHiddenRows: boolean;
  removeSpans: boolean;
  /** New <dimension ref>, or null to leave it unchanged. */
  newDimensionRef: string | null;
  sqrefBox: ClampBox | null;
  /** Bounding box of the cells that will remain, or null if none remain. */
  kept: RangeRef | null;
}

/** Bounding box of the cells that survive the given row / column limits. */
export function keptExtent(scan: SheetScan, rowLimit: number, colLimit: number): RangeRef | null {
  let r1 = Infinity;
  let c1 = Infinity;
  let r2 = 0;
  let c2 = 0;
  if (scan.valuedCells > 0) {
    r1 = scan.firstDataRow;
    c1 = scan.minDataCol;
    r2 = scan.lastDataRow;
    c2 = scan.maxDataCol;
  }
  const lastCol = Math.min(colLimit, MAX_COLS);
  for (let c = 1; c <= lastCol; c++) {
    if ((scan.emptyMaxRow[c] ?? 0) === 0) continue; // no empty cell in this column
    const minRow = scan.emptyMinRow[c] ?? Infinity;
    if (minRow > rowLimit) continue;
    if (c < c1) c1 = c;
    if (c > c2) c2 = c;
    if (minRow < r1) r1 = minRow;
    const maxRow = Math.min(scan.emptyMaxRow[c] ?? 0, rowLimit);
    if (maxRow > r2) r2 = maxRow;
  }
  if (r2 === 0 || c2 === 0) return null;
  return { r1, c1, r2, c2 };
}

export function planSheet(scan: SheetScan, rules: RuleOptions): SheetPlan {
  const rowLimit = rules.TRAILING_EMPTY_ROWS ? scan.lastDataRow : Infinity;
  const colLimit = rules.EMPTY_STYLED_CELLS ? Math.min(scan.maxDataCol + 2, MAX_COLS) : Infinity;
  const kept = keptExtent(scan, rowLimit, colLimit);

  let newDimensionRef: string | null = null;
  if (rules.DIMENSION && scan.dimensionRef !== null) {
    const ref = kept ? formatRange(kept) : 'A1';
    if (ref !== scan.dimensionRef) newDimensionRef = ref;
  }

  return {
    rowLimit,
    colLimit,
    keepTrailingHiddenRows: !scan.zeroHeight,
    removeSpans: rules.ROW_SPANS,
    newDimensionRef,
    sqrefBox: rules.RANGE_TRIMMING && kept ? { maxRow: kept.r2, maxCol: kept.c2 } : null,
    kept,
  };
}

/** Estimated number of empty cells the default trimming rules would remove. */
export function estimateRemovableCells(scan: SheetScan): number {
  const colLimit = Math.min(scan.maxDataCol + 2, MAX_COLS);
  let right = 0;
  for (let c = colLimit + 1; c <= MAX_COLS; c++) right += scan.emptyCountInDataRows[c] ?? 0;
  return right + scan.trailingEmptyCells;
}
