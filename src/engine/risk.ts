import type { DefinedName, SheetInfo } from './opc/package.js';
import type { RangeAtRisk } from './types.js';
import { indexToCol, parseRange } from './xml/refs.js';

export interface SheetBoundary {
  sheet: SheetInfo;
  /** Rows above this index are trimmed (Infinity = none). */
  rowLimit: number;
  /** Empty cells right of this column are trimmed (Infinity = none). */
  colLimit: number;
  autoFilterRef: string | null;
}

// Sheet-qualified explicit cell areas, e.g. Sheet1!$A$1:$C$10 or 'My Sheet'!A1.
// Whole-row / whole-column references (A:A, 1:1) are intentional and not reported.
const QUALIFIED_AREA =
  /(?:'((?:[^']|'')+)'|([\p{L}_][\p{L}\p{N}_.]*))!(\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)/gu;

function beyond(ref: string, b: SheetBoundary): string | null {
  const r = parseRange(ref.replace(/\$/g, ''));
  if (!r) return null;
  const reasons: string[] = [];
  if (r.r2 > b.rowLimit) reasons.push(`rows beyond ${b.rowLimit}`);
  if (r.c2 > b.colLimit) reasons.push(`columns beyond ${indexToCol(b.colLimit)}`);
  return reasons.length ? `references ${reasons.join(' and ')}, outside the trimmed range` : null;
}

/** Lists defined names, print areas and autofilters that reach beyond the trimmed region. */
export function findRangesAtRisk(names: DefinedName[], boundaries: SheetBoundary[]): RangeAtRisk[] {
  const byName = new Map(boundaries.map((b) => [b.sheet.name.toLowerCase(), b]));
  const out: RangeAtRisk[] = [];
  for (const dn of names) {
    if (dn.formula.includes('[')) continue; // external workbook references
    QUALIFIED_AREA.lastIndex = 0;
    let m: RegExpExecArray | null;
    while ((m = QUALIFIED_AREA.exec(dn.formula)) !== null) {
      const sheetName = m[1] !== undefined ? m[1].replace(/''/g, "'") : (m[2] ?? '');
      const b = byName.get(sheetName.toLowerCase());
      if (!b) continue;
      const ref = m[3] ?? '';
      const detail = beyond(ref, b);
      if (!detail) continue;
      const isPrint = /^_xlnm\.Print_(Area|Titles)$/i.test(dn.name);
      out.push({ kind: isPrint ? 'printArea' : 'definedName', name: dn.name, sheet: b.sheet.name, ref, detail });
    }
  }
  for (const b of boundaries) {
    if (!b.autoFilterRef) continue;
    const detail = beyond(b.autoFilterRef, b);
    if (detail) out.push({ kind: 'autoFilter', name: 'AutoFilter', sheet: b.sheet.name, ref: b.autoFilterRef, detail });
  }
  return out;
}
