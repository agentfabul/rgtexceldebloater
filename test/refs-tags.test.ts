import { describe, expect, it } from 'vitest';
import { clampSqref, colToIndex, indexToCol, parseCellRef, parseRange } from '../src/engine/xml/refs.js';
import { findTagEnd, getAttribute, removeAttribute, setAttribute, toSelfClosing } from '../src/engine/xml/tags.js';

describe('cell references', () => {
  it('converts column letters both ways at the boundaries', () => {
    expect(colToIndex('A')).toBe(1);
    expect(colToIndex('Z')).toBe(26);
    expect(colToIndex('AA')).toBe(27);
    expect(colToIndex('XFD')).toBe(16384);
    expect(colToIndex('XFE')).toBe(0);
    expect(indexToCol(16384)).toBe('XFD');
    expect(indexToCol(703)).toBe('AAA');
  });

  it('rejects invalid cell references', () => {
    expect(parseCellRef('A0')).toBeNull();
    expect(parseCellRef('A1048577')).toBeNull();
    expect(parseCellRef('1A')).toBeNull();
    expect(parseCellRef('$B$12')).toEqual({ row: 12, col: 2 });
  });

  it('normalises reversed ranges', () => {
    expect(parseRange('C5:A1')).toEqual({ r1: 1, c1: 1, r2: 5, c2: 3 });
  });
});

describe('clampSqref', () => {
  const box = { maxRow: 586, maxCol: 7 };

  it('shrinks only the bottom-right corner', () => {
    expect(clampSqref('A1:XFD1048576', box)).toBe('A1:G586');
    expect(clampSqref('B2:C1048576 E5', box)).toBe('B2:C586 E5');
  });

  it('never moves an anchor or drops a range that starts outside the box', () => {
    expect(clampSqref('H1:XFD10 A1:A2000', box)).toBe('H1:XFD10 A1:A586');
    expect(clampSqref('A600:B700', box)).toBe('A600:B700');
  });

  it('returns the input unchanged when nothing changes or it cannot be parsed', () => {
    expect(clampSqref('A1:B2', box)).toBe('A1:B2');
    expect(clampSqref('A:A', box)).toBe('A:A');
    expect(clampSqref('A1:B2 junk', box)).toBe('A1:B2 junk');
  });

  it('writes single cells in short form', () => {
    expect(clampSqref('G586:Z9999', box)).toBe('G586');
  });
});

describe('tag helpers', () => {
  it('finds the end of a tag whose attribute contains ">"', () => {
    const s = '<c r="A1" x="a>b"/><next/>';
    expect(findTagEnd(s, 0)).toBe('<c r="A1" x="a>b"/>'.length);
    expect(findTagEnd('<c r="A1', 0)).toBe(-1);
  });

  it('reads, sets and removes attributes without touching the rest', () => {
    const tag = '<row r="5" spans="1:16384" xr:r="9" ht="20">';
    expect(getAttribute(tag, 'r')).toBe('5');
    expect(removeAttribute(tag, 'spans')).toBe('<row r="5" xr:r="9" ht="20">');
    expect(setAttribute("<dimension ref='A1:XFD5'/>", 'ref', 'A1:C5')).toBe("<dimension ref='A1:C5'/>");
    expect(toSelfClosing('<row r="7" hidden="1" >')).toBe('<row r="7" hidden="1"/>');
  });
});
