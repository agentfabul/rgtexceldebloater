import { CorruptFileError, IntegrityError, UnsupportedFileError } from '../errors.js';
import { MAX_ROWS, clampSqref, colOfRef } from '../xml/refs.js';
import {
  findTagEnd,
  getAttribute,
  insertAttribute,
  isXmlWhitespace,
  localName,
  removeAttribute,
  setAttribute,
  tagName,
  toSelfClosing,
} from '../xml/tags.js';
import type { SheetPlan } from './plan.js';

export interface TransformStats {
  rowsRemoved: number;
  hiddenRowsKept: number;
  cellsRemoved: number;
  spansRemoved: number;
  sqrefsTrimmed: number;
  dimensionRewritten: boolean;
}

type RowMode = 'keep' | 'drop' | 'stub';

/** Longest markup prefix we must see before classifying a token ("<![CDATA["). */
const MIN_LOOKAHEAD = 9;

/**
 * Streaming, byte-faithful worksheet rewriter.
 *
 * The input is scanned as a sequence of tokens. Text that is kept is emitted as
 * verbatim slices of the input; only the edits described by the plan are applied:
 *   - rows beyond plan.rowLimit are dropped (hidden ones are kept as empty stubs),
 *   - empty cells beyond plan.colLimit are dropped,
 *   - `spans` attributes are removed from rows,
 *   - `<dimension ref>` is rewritten,
 *   - conditional formatting / data validation sqref ranges are clamped.
 * Cells that contain anything (value, formula, inline string, ...) are never dropped;
 * if the plan would require it the transform aborts with an IntegrityError.
 */
export class SheetTransformer {
  readonly stats: TransformStats = {
    rowsRemoved: 0,
    hiddenRowsKept: 0,
    cellsRemoved: 0,
    spansRemoved: 0,
    sqrefsTrimmed: 0,
    dimensionRewritten: false,
  };

  private buf = '';
  private pos = 0;
  /** Start of input that is kept but not yet emitted; -1 while suppressing. */
  private emitFrom = 0;
  /** Start of a pending (possibly dropped) cell; nothing at/after it may be emitted. */
  private hold = -1;
  private out: string[] = [];
  private prevTokenEnd = 0;
  private wsSincePrev = true;

  private inSheetData = false;
  private inRow = false;
  private rowMode: RowMode = 'keep';
  private rowIdx = 0;
  private lastRowIdx = 0;
  private prevCol = 0;
  private rowOtherDepth = 0;

  private inCell = false;
  private cellDepth = 0;
  private cellNonEmpty = false;
  private cellCandidate = false;

  private cfdvDepth = 0;
  private sqrefCapture = false;

  constructor(private readonly plan: SheetPlan, private readonly partName: string) {}

  push(text: string): string {
    this.buf = this.pos === 0 && this.buf.length === 0 ? text : this.buf + text;
    this.scan(false);
    return this.flush();
  }

  end(): string {
    this.scan(true);
    if (this.pos < this.buf.length) {
      throw new CorruptFileError(`Sheet "${this.partName}" ends with incomplete markup.`);
    }
    if (this.inRow || this.inCell || this.inSheetData) {
      throw new CorruptFileError(`Sheet "${this.partName}" ends inside sheetData.`);
    }
    return this.flush();
  }

  private scan(final: boolean): void {
    const buf = this.buf;
    const len = buf.length;
    while (this.pos < len) {
      const lt = buf.indexOf('<', this.pos);
      if (lt < 0) {
        if (this.sqrefCapture && !final) return;
        if (!final && isXmlWhitespace(buf, this.pos, len)) return; // keep so it can be dropped with a following element
        this.onText(this.pos, len);
        this.pos = len;
        return;
      }
      // Leave the preceding text unconsumed until the markup after it is complete, so a
      // whitespace run can still be dropped together with the element that follows it.
      if (!final && len - lt < MIN_LOOKAHEAD) return;
      const end = this.markupEnd(lt);
      if (end < 0) {
        if (final) throw new CorruptFileError(`Sheet "${this.partName}" contains unterminated markup.`);
        return;
      }
      if (lt > this.pos) {
        this.onText(this.pos, lt);
        this.pos = lt;
      }
      this.onMarkup(lt, end);
      this.prevTokenEnd = end;
      this.wsSincePrev = true;
      this.pos = end;
    }
  }

  private markupEnd(lt: number): number {
    const buf = this.buf;
    if (buf.startsWith('<!--', lt)) {
      const i = buf.indexOf('-->', lt + 4);
      return i < 0 ? -1 : i + 3;
    }
    if (buf.startsWith('<![CDATA[', lt)) {
      const i = buf.indexOf(']]>', lt + 9);
      return i < 0 ? -1 : i + 3;
    }
    return findTagEnd(buf, lt);
  }

  // ---- emission helpers -------------------------------------------------

  private cut(a: number, b: number): void {
    if (this.emitFrom >= 0 && a > this.emitFrom) this.out.push(this.buf.slice(this.emitFrom, a));
    if (this.emitFrom >= 0 && b > this.emitFrom) this.emitFrom = b;
    else if (this.emitFrom < 0) this.emitFrom = b;
  }

  private replace(a: number, b: number, text: string): void {
    this.cut(a, b);
    this.out.push(text);
  }

  private suppressFrom(a: number): void {
    if (this.emitFrom >= 0 && a > this.emitFrom) this.out.push(this.buf.slice(this.emitFrom, a));
    this.emitFrom = -1;
  }

  private dropStart(lt: number): number {
    return this.wsSincePrev && this.prevTokenEnd <= lt ? this.prevTokenEnd : lt;
  }

  private flush(): string {
    const limit = this.hold >= 0 ? this.hold : this.pos;
    if (this.emitFrom >= 0 && limit > this.emitFrom) {
      this.out.push(this.buf.slice(this.emitFrom, limit));
      this.emitFrom = limit;
    }
    let base = this.pos;
    if (this.hold >= 0 && this.hold < base) base = this.hold;
    if (this.emitFrom >= 0 && this.emitFrom < base) base = this.emitFrom;
    if (base > 0) {
      this.buf = this.buf.slice(base);
      this.pos -= base;
      if (this.hold >= 0) this.hold -= base;
      if (this.emitFrom >= 0) this.emitFrom -= base;
      this.prevTokenEnd = Math.max(0, this.prevTokenEnd - base);
    }
    const result = this.out.length === 1 ? (this.out[0] as string) : this.out.join('');
    this.out = [];
    return result;
  }

  // ---- token handlers ---------------------------------------------------

  private onText(a: number, b: number): void {
    if (this.sqrefCapture) {
      this.onSqrefText(a, b);
      return;
    }
    const ws = isXmlWhitespace(this.buf, a, b);
    if (!ws) {
      this.wsSincePrev = false;
      if (this.inCell) this.cellNonEmpty = true;
    }
  }

  private onSqrefText(a: number, b: number): void {
    const box = this.plan.sqrefBox;
    if (!box) return;
    const raw = this.buf.slice(a, b);
    const clamped = clampSqref(raw, box);
    if (clamped !== raw) {
      this.replace(a, b, clamped);
      this.stats.sqrefsTrimmed++;
    }
    this.wsSincePrev = false;
  }

  private onMarkup(lt: number, end: number): void {
    const buf = this.buf;
    const c1 = buf.charCodeAt(lt + 1);
    if (c1 === 0x21 /* ! */ || c1 === 0x3f /* ? */) {
      if (this.inCell) this.cellNonEmpty = true;
      return;
    }
    const qname = tagName(buf, lt, end);
    const local = localName(qname);
    if (c1 === 0x2f /* / */) {
      this.onEndTag(local, end);
      return;
    }
    const selfClosing = buf.charCodeAt(end - 2) === 0x2f;
    this.onStartTag(local, lt, end, selfClosing);
  }

  private onStartTag(local: string, lt: number, end: number, selfClosing: boolean): void {
    if (this.inCell) {
      this.cellNonEmpty = true;
      if (!selfClosing) this.cellDepth++;
      return;
    }
    if (this.inRow) {
      if (this.rowOtherDepth > 0) {
        if (!selfClosing) this.rowOtherDepth++;
        return;
      }
      if (local === 'c') {
        this.startCell(lt, end, selfClosing);
        return;
      }
      // Non-cell row content (e.g. extLst) counts as data for the analysis, so such
      // a row is never planned for removal. Guard against disagreement anyway.
      if (this.rowMode !== 'keep') this.disagreement(`row ${this.rowIdx} has non-cell content`);
      if (!selfClosing) this.rowOtherDepth = 1;
      return;
    }
    if (this.inSheetData) {
      if (local !== 'row') throw new UnsupportedFileError(`Unexpected <${local}> inside sheetData of "${this.partName}".`);
      this.startRow(lt, end, selfClosing);
      return;
    }
    this.onOutsideStartTag(local, lt, end, selfClosing);
  }

  private onOutsideStartTag(local: string, lt: number, end: number, selfClosing: boolean): void {
    const plan = this.plan;
    switch (local) {
      case 'sheetData':
        if (!selfClosing) this.inSheetData = true;
        return;
      case 'dimension':
        if (plan.newDimensionRef !== null) {
          const raw = this.buf.slice(lt, end);
          const next = setAttribute(raw, 'ref', plan.newDimensionRef);
          if (next !== raw) {
            this.replace(lt, end, next);
            this.stats.dimensionRewritten = true;
          }
        }
        return;
      case 'conditionalFormatting':
      case 'dataValidation': {
        if (!selfClosing) this.cfdvDepth++;
        if (!plan.sqrefBox) return;
        const raw = this.buf.slice(lt, end);
        const sqref = getAttribute(raw, 'sqref');
        if (sqref === undefined) return;
        const clamped = clampSqref(sqref, plan.sqrefBox);
        if (clamped !== sqref) {
          this.replace(lt, end, setAttribute(raw, 'sqref', clamped));
          this.stats.sqrefsTrimmed++;
        }
        return;
      }
      case 'sqref':
        if (this.cfdvDepth > 0 && !selfClosing && plan.sqrefBox) this.sqrefCapture = true;
        return;
      default:
        return;
    }
  }

  private onEndTag(local: string, end: number): void {
    if (this.inCell) {
      if (this.cellDepth > 0) {
        this.cellDepth--;
        return;
      }
      if (local !== 'c') throw new CorruptFileError(`Mismatched </${local}> inside a cell of "${this.partName}".`);
      this.endCell(end);
      return;
    }
    if (this.inRow) {
      if (this.rowOtherDepth > 0) {
        this.rowOtherDepth--;
        return;
      }
      if (local !== 'row') throw new CorruptFileError(`Mismatched </${local}> inside a row of "${this.partName}".`);
      this.endRow(end);
      return;
    }
    if (this.inSheetData) {
      if (local === 'sheetData') this.inSheetData = false;
      return;
    }
    if (local === 'conditionalFormatting' || local === 'dataValidation') this.cfdvDepth--;
    else if (local === 'sqref') this.sqrefCapture = false;
  }

  // ---- rows and cells ---------------------------------------------------

  private startRow(lt: number, end: number, selfClosing: boolean): void {
    const raw = this.buf.slice(lt, end);
    const r = getAttribute(raw, 'r');
    let idx: number;
    if (r !== undefined) {
      idx = Number(r);
      if (!Number.isInteger(idx) || idx < 1 || idx > MAX_ROWS) {
        throw new UnsupportedFileError(`Invalid row number "${r}" in "${this.partName}".`);
      }
    } else {
      idx = this.lastRowIdx + 1;
    }
    this.rowIdx = idx;
    this.lastRowIdx = idx;
    this.prevCol = 0;
    this.rowOtherDepth = 0;
    const plan = this.plan;

    if (idx > plan.rowLimit) {
      const hidden = getAttribute(raw, 'hidden');
      if ((hidden === '1' || hidden === 'true') && plan.keepTrailingHiddenRows) {
        // Keep the row so it stays hidden, but without its (empty) cells.
        let tag = raw;
        if (plan.removeSpans) {
          const t2 = removeAttribute(tag, 'spans');
          if (t2 !== tag) this.stats.spansRemoved++;
          tag = t2;
        }
        if (r === undefined) tag = insertAttribute(tag, 'r', String(idx));
        tag = toSelfClosing(tag);
        this.replace(lt, end, tag);
        this.stats.hiddenRowsKept++;
        if (!selfClosing) {
          this.inRow = true;
          this.rowMode = 'stub';
          this.suppressFrom(end);
        }
        return;
      }
      this.stats.rowsRemoved++;
      const from = this.dropStart(lt);
      if (selfClosing) {
        this.cut(from, end);
      } else {
        this.inRow = true;
        this.rowMode = 'drop';
        this.suppressFrom(from);
      }
      return;
    }

    if (plan.removeSpans) {
      const t2 = removeAttribute(raw, 'spans');
      if (t2 !== raw) {
        this.replace(lt, end, t2);
        this.stats.spansRemoved++;
      }
    }
    if (!selfClosing) {
      this.inRow = true;
      this.rowMode = 'keep';
    }
  }

  private endRow(end: number): void {
    this.inRow = false;
    if (this.rowMode !== 'keep') this.emitFrom = end;
  }

  private startCell(lt: number, end: number, selfClosing: boolean): void {
    if (this.rowMode !== 'keep') {
      this.stats.cellsRemoved++;
      if (!selfClosing) this.openCell(false);
      return;
    }
    const raw = this.buf.slice(lt, end);
    const r = getAttribute(raw, 'r');
    const col = r !== undefined ? colOfRef(r) : this.prevCol + 1;
    if (col === 0) throw new UnsupportedFileError(`Invalid cell reference "${r ?? ''}" in "${this.partName}".`);
    this.prevCol = col;
    if (col <= this.plan.colLimit) {
      if (!selfClosing) this.openCell(false);
      return;
    }
    const from = this.dropStart(lt);
    if (selfClosing) {
      this.cut(from, end);
      this.stats.cellsRemoved++;
      return;
    }
    this.openCell(true);
    this.hold = from;
  }

  private openCell(candidate: boolean): void {
    this.inCell = true;
    this.cellDepth = 0;
    this.cellNonEmpty = false;
    this.cellCandidate = candidate;
  }

  private endCell(end: number): void {
    this.inCell = false;
    if (this.rowMode !== 'keep') {
      if (this.cellNonEmpty) this.disagreement(`row ${this.rowIdx} contains a non-empty cell`);
      return;
    }
    if (!this.cellCandidate) return;
    const from = this.hold;
    this.hold = -1;
    this.cellCandidate = false;
    if (!this.cellNonEmpty) {
      this.cut(from, end);
      this.stats.cellsRemoved++;
    }
  }

  private disagreement(detail: string): never {
    throw new IntegrityError([`Refusing to remove data in "${this.partName}": ${detail}.`]);
  }
}
