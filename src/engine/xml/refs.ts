export const MAX_ROWS = 1_048_576;
export const MAX_COLS = 16_384;

export interface CellRef {
  row: number;
  col: number;
}

export interface RangeRef {
  r1: number;
  c1: number;
  r2: number;
  c2: number;
}

/** Column letters to 1-based index ("A" -> 1, "XFD" -> 16384). Returns 0 when invalid. */
export function colToIndex(letters: string): number {
  if (letters.length === 0 || letters.length > 3) return 0;
  let n = 0;
  for (let i = 0; i < letters.length; i++) {
    const c = letters.charCodeAt(i);
    let v: number;
    if (c >= 65 && c <= 90) v = c - 64;
    else if (c >= 97 && c <= 122) v = c - 96;
    else return 0;
    n = n * 26 + v;
  }
  return n <= MAX_COLS ? n : 0;
}

export function indexToCol(index: number): string {
  let n = index;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

const CELL_RE = /^\$?([A-Za-z]{1,3})\$?([1-9][0-9]{0,6})$/;

/** Parses "B12" / "$B$12". Returns null when not a valid single-cell reference. */
export function parseCellRef(ref: string): CellRef | null {
  const m = CELL_RE.exec(ref);
  if (!m) return null;
  const col = colToIndex(m[1] as string);
  const row = Number(m[2]);
  if (col === 0 || row > MAX_ROWS) return null;
  return { row, col };
}

/** Column index of a cell reference string, 0 when invalid. Hot path: avoids regex. */
export function colOfRef(ref: string): number {
  let n = 0;
  let i = 0;
  for (; i < ref.length; i++) {
    const c = ref.charCodeAt(i);
    if (c >= 65 && c <= 90) n = n * 26 + (c - 64);
    else if (c >= 97 && c <= 122) n = n * 26 + (c - 96);
    else break;
  }
  if (i === 0 || i > 3 || n > MAX_COLS) return 0;
  return i < ref.length ? n : 0;
}

export function formatCell(row: number, col: number): string {
  return `${indexToCol(col)}${row}`;
}

export function formatRange(r: RangeRef): string {
  const a = formatCell(r.r1, r.c1);
  if (r.r1 === r.r2 && r.c1 === r.c2) return a;
  return `${a}:${formatCell(r.r2, r.c2)}`;
}

/** Parses "A1:C5" or "A1" (no whole-row/column forms). */
export function parseRange(ref: string): RangeRef | null {
  const parts = ref.split(':');
  if (parts.length === 1) {
    const a = parseCellRef(parts[0] as string);
    return a ? { r1: a.row, c1: a.col, r2: a.row, c2: a.col } : null;
  }
  if (parts.length !== 2) return null;
  const a = parseCellRef(parts[0] as string);
  const b = parseCellRef(parts[1] as string);
  if (!a || !b) return null;
  return {
    r1: Math.min(a.row, b.row),
    c1: Math.min(a.col, b.col),
    r2: Math.max(a.row, b.row),
    c2: Math.max(a.col, b.col),
  };
}

export interface ClampBox {
  maxRow: number;
  maxCol: number;
}

/**
 * Shrinks the bottom-right corner of every range in an sqref list to the box.
 * The top-left corner of every range is never moved and no range is ever removed,
 * so relative references in conditional-format / validation formulas keep their
 * anchor. Ranges whose top-left lies outside the box are left unchanged. If any part
 * cannot be parsed the input is returned unchanged.
 */
export function clampSqref(sqref: string, box: ClampBox): string {
  const items = sqref.trim().split(/\s+/);
  if (items.length === 0 || items[0] === '') return sqref;
  let changed = false;
  const out: string[] = [];
  for (const item of items) {
    const r = parseRange(item);
    if (!r) return sqref;
    if (r.r1 > box.maxRow || r.c1 > box.maxCol) {
      out.push(item);
      continue;
    }
    const clamped: RangeRef = { ...r, r2: Math.min(r.r2, box.maxRow), c2: Math.min(r.c2, box.maxCol) };
    if (clamped.r2 !== r.r2 || clamped.c2 !== r.c2) {
      changed = true;
      out.push(formatRange(clamped));
    } else {
      out.push(item);
    }
  }
  return changed ? out.join(' ') : sqref;
}
