import { createHash, type Hash } from 'node:crypto';
import { SaxesParser, type SaxesTagPlain } from 'saxes';
import { CorruptFileError, UnsupportedFileError } from '../errors.js';
import { MAX_COLS, MAX_ROWS, formatCell, parseCellRef } from '../xml/refs.js';
import { isXmlWhitespace, localName } from '../xml/tags.js';

/**
 * Result of one streaming pass over a worksheet with a real XML parser (saxes).
 * Used both to plan the transform and, run on the output, to verify it.
 */
export interface SheetScan {
  xmlBytes: number;
  /** Highest row number present in sheetData. */
  declaredRows: number;
  rowElements: number;
  dataRowCount: number;
  /** Last row containing a value, formula, inline string or other non-empty content (0 = none). */
  lastDataRow: number;
  firstDataRow: number;
  minDataCol: number;
  maxDataCol: number;
  valuedCells: number;
  emptyCells: number;
  /** Per column (1-based): smallest / largest row index holding an empty cell. */
  emptyMinRow: Int32Array;
  emptyMaxRow: Int32Array;
  /** Per column: number of empty cells located in rows up to the last data row. */
  emptyCountInDataRows: Float64Array;
  trailingRows: number;
  trailingHiddenRows: number;
  trailingEmptyCells: number;
  rowsWithSpans: number;
  dimensionRef: string | null;
  zeroHeight: boolean;
  autoFilterRef: string | null;
  conditionalFormats: number;
  dataValidations: number;
  mergeCells: number;
  /** SHA-256 over every valued cell (reference, attributes, full content) in document order. */
  valuedDigest: string;
  /** SHA-256 over everything outside sheetData, excluding the attributes this tool may rewrite. */
  outsideDigest: string;
}

const NO_ROW = 0x7fffffff;
const EXCLUDED_ATTRS: Record<string, string> = {
  dimension: 'ref',
  conditionalFormatting: 'sqref',
  dataValidation: 'sqref',
};

function sortedAttrs(attrs: Record<string, string>, skip?: string): string {
  const keys = Object.keys(attrs).sort();
  let s = '';
  for (const k of keys) {
    if (k === skip) continue;
    s += ` ${k}=${attrs[k] ?? ''}`;
  }
  return s;
}

/** Incremental analyzer: feed decoded XML text with write(), then call finish(). */
export class SheetAnalyzer {
  private readonly parser: SaxesParser<{ xmlns: false; position: false }>;
  private readonly valuedHash: Hash = createHash('sha256');
  private readonly outsideHash: Hash = createHash('sha256');
  private readonly stack: string[] = [];
  private bytes = 0;

  private sheetDataDepth = 0;
  private cfdvDepth = 0;
  private excludedTextDepth = 0;

  // row state
  private rowIdx = 0;
  private lastRowIdx = 0;
  private rowHasData = false;
  private rowHidden = false;
  private rowEmpty = 0;
  private prevCol = 0;
  private pendingCols = new Map<number, number>();

  // cell state
  private cellOpen = false;
  private cellCol = 0;
  private cellRef = '';
  private cellAttrs = '';
  private cellContent = false;
  private cellSer = '';

  private readonly s: SheetScan = {
    xmlBytes: 0,
    declaredRows: 0,
    rowElements: 0,
    dataRowCount: 0,
    lastDataRow: 0,
    firstDataRow: 0,
    minDataCol: 0,
    maxDataCol: 0,
    valuedCells: 0,
    emptyCells: 0,
    emptyMinRow: new Int32Array(MAX_COLS + 1).fill(NO_ROW),
    emptyMaxRow: new Int32Array(MAX_COLS + 1),
    emptyCountInDataRows: new Float64Array(MAX_COLS + 1),
    trailingRows: 0,
    trailingHiddenRows: 0,
    trailingEmptyCells: 0,
    rowsWithSpans: 0,
    dimensionRef: null,
    zeroHeight: false,
    autoFilterRef: null,
    conditionalFormats: 0,
    dataValidations: 0,
    mergeCells: 0,
    valuedDigest: '',
    outsideDigest: '',
  };

  constructor(private readonly partName: string) {
    this.parser = new SaxesParser({ xmlns: false, position: false });
    this.parser.on('error', (err) => {
      throw new CorruptFileError(`Sheet "${partName}" is not well-formed XML: ${err.message}`, { cause: err });
    });
    this.parser.on('opentag', (tag) => this.onOpen(tag));
    this.parser.on('closetag', (tag) => this.onClose(tag));
    this.parser.on('text', (t) => this.onText(t));
    this.parser.on('cdata', (t) => this.onCdata(t));
    this.parser.on('comment', () => this.onOpaque());
    this.parser.on('processinginstruction', () => this.onOpaque());
  }

  write(text: string, byteCount: number): void {
    this.bytes += byteCount;
    this.parser.write(text);
  }

  finish(): SheetScan {
    this.parser.close();
    this.s.xmlBytes = this.bytes;
    this.s.valuedDigest = this.valuedHash.digest('hex');
    this.s.outsideDigest = this.outsideHash.digest('hex');
    return this.s;
  }

  private onOpen(tag: SaxesTagPlain): void {
    const name = tag.name;
    const local = localName(name);
    this.stack.push(local);
    const depth = this.stack.length;

    if (this.sheetDataDepth === 0) {
      if (local === 'sheetData') {
        this.sheetDataDepth = depth;
        this.outsideHash.update('<sheetData>');
        return;
      }
      this.outsideHash.update(`<${name}${sortedAttrs(tag.attributes, EXCLUDED_ATTRS[local])}>`);
      this.captureOutside(local, tag.attributes, depth);
      return;
    }

    const rel = depth - this.sheetDataDepth;
    if (rel === 1) {
      if (local !== 'row') {
        throw new UnsupportedFileError(`Unexpected <${name}> inside sheetData of "${this.partName}".`);
      }
      this.startRow(tag.attributes);
    } else if (rel === 2) {
      if (local === 'c') this.startCell(tag.attributes);
      else this.rowHasData = true; // e.g. extLst on a row: keep the row
    } else if (this.cellOpen) {
      this.cellContent = true;
      this.cellSer += `<${name}${sortedAttrs(tag.attributes)}>`;
    }
  }

  private captureOutside(local: string, attrs: Record<string, string>, depth: number): void {
    switch (local) {
      case 'dimension':
        this.s.dimensionRef = attrs['ref'] ?? null;
        break;
      case 'sheetFormatPr':
        this.s.zeroHeight = attrs['zeroHeight'] === '1' || attrs['zeroHeight'] === 'true';
        break;
      case 'autoFilter':
        if (depth === 2) this.s.autoFilterRef = attrs['ref'] ?? null;
        break;
      case 'conditionalFormatting':
        this.s.conditionalFormats++;
        this.cfdvDepth++;
        break;
      case 'dataValidation':
        this.s.dataValidations++;
        this.cfdvDepth++;
        break;
      case 'mergeCell':
        this.s.mergeCells++;
        break;
      case 'sqref':
        if (this.cfdvDepth > 0) this.excludedTextDepth++;
        break;
      default:
        break;
    }
  }

  private onClose(tag: SaxesTagPlain): void {
    const depth = this.stack.length;
    const local = this.stack.pop() ?? '';
    if (this.sheetDataDepth === 0) {
      this.outsideHash.update(`</${tag.name}>`);
      if (local === 'conditionalFormatting' || local === 'dataValidation') this.cfdvDepth--;
      else if (local === 'sqref' && this.excludedTextDepth > 0) this.excludedTextDepth--;
      return;
    }
    const rel = depth - this.sheetDataDepth;
    if (rel === 0) {
      this.sheetDataDepth = 0;
      this.outsideHash.update('</sheetData>');
    } else if (rel === 1) {
      this.endRow();
    } else if (rel === 2) {
      if (local === 'c') this.endCell();
    } else if (this.cellOpen) {
      this.cellSer += `</${tag.name}>`;
    }
  }

  private onText(t: string): void {
    if (this.cellOpen) {
      if (!isXmlWhitespace(t)) this.cellContent = true;
      this.cellSer += t;
    } else if (this.sheetDataDepth === 0 && this.excludedTextDepth === 0) {
      this.outsideHash.update(t);
    }
  }

  private onCdata(t: string): void {
    if (this.cellOpen) {
      this.cellContent = true;
      this.cellSer += `<![CDATA[${t}]]>`;
    } else if (this.sheetDataDepth === 0 && this.excludedTextDepth === 0) {
      this.outsideHash.update(t);
    }
  }

  private onOpaque(): void {
    if (this.cellOpen) this.cellContent = true;
  }

  private startRow(attrs: Record<string, string>): void {
    const r = attrs['r'];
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
    this.rowHasData = false;
    this.rowHidden = attrs['hidden'] === '1' || attrs['hidden'] === 'true';
    this.rowEmpty = 0;
    this.prevCol = 0;
    this.s.rowElements++;
    if (attrs['spans'] !== undefined) this.s.rowsWithSpans++;
    if (idx > this.s.declaredRows) this.s.declaredRows = idx;
  }

  private endRow(): void {
    const s = this.s;
    if (this.rowHasData) {
      s.dataRowCount++;
      if (this.rowIdx > s.lastDataRow) s.lastDataRow = this.rowIdx;
      for (const [col, n] of this.pendingCols) s.emptyCountInDataRows[col] = (s.emptyCountInDataRows[col] ?? 0) + n;
      this.pendingCols.clear();
      s.trailingRows = 0;
      s.trailingHiddenRows = 0;
      s.trailingEmptyCells = 0;
    } else {
      s.trailingRows++;
      if (this.rowHidden) s.trailingHiddenRows++;
      s.trailingEmptyCells += this.rowEmpty;
    }
  }

  private startCell(attrs: Record<string, string>): void {
    const r = attrs['r'];
    let col: number;
    if (r !== undefined) {
      const ref = parseCellRef(r);
      if (!ref) throw new UnsupportedFileError(`Invalid cell reference "${r}" in "${this.partName}".`);
      col = ref.col;
    } else {
      col = this.prevCol + 1;
      if (col > MAX_COLS) throw new UnsupportedFileError(`Too many cells in row ${this.rowIdx} of "${this.partName}".`);
    }
    this.prevCol = col;
    this.cellCol = col;
    this.cellRef = r ?? formatCell(this.rowIdx, col);
    this.cellAttrs = sortedAttrs(attrs, 'r');
    this.cellContent = false;
    this.cellSer = '';
    this.cellOpen = true;
  }

  private endCell(): void {
    this.cellOpen = false;
    const s = this.s;
    const col = this.cellCol;
    const row = this.rowIdx;
    if (this.cellContent) {
      s.valuedCells++;
      this.rowHasData = true;
      if (s.firstDataRow === 0 || row < s.firstDataRow) s.firstDataRow = row;
      if (s.minDataCol === 0 || col < s.minDataCol) s.minDataCol = col;
      if (col > s.maxDataCol) s.maxDataCol = col;
      this.valuedHash.update(`${this.cellRef}\u0001${this.cellAttrs}\u0001${this.cellSer}\u0002`);
    } else {
      s.emptyCells++;
      this.rowEmpty++;
      if (row < (s.emptyMinRow[col] ?? NO_ROW)) s.emptyMinRow[col] = row;
      if (row > (s.emptyMaxRow[col] ?? 0)) s.emptyMaxRow[col] = row;
      this.pendingCols.set(col, (this.pendingCols.get(col) ?? 0) + 1);
    }
  }
}

export const EMPTY_ROW_SENTINEL = NO_ROW;
