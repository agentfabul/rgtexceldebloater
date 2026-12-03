import { describe, expect, it } from 'vitest';
import { DEFAULT_RULES } from '../src/engine/rules.js';
import { SheetAnalyzer } from '../src/engine/sheet/analyze.js';
import { planSheet, type SheetPlan } from '../src/engine/sheet/plan.js';
import { SheetTransformer } from '../src/engine/sheet/transform.js';
import { IntegrityError } from '../src/engine/errors.js';
import { cell, row, sheetXml } from './helpers/xlsx.js';

function analyze(xml: string) {
  const a = new SheetAnalyzer('test.xml');
  a.write(xml, Buffer.byteLength(xml));
  return a.finish();
}

function transform(xml: string, plan: SheetPlan, chunk = Infinity): { out: string; t: SheetTransformer } {
  const t = new SheetTransformer(plan, 'test.xml');
  let out = '';
  for (let i = 0; i < xml.length; i += chunk) out += t.push(xml.slice(i, i + chunk));
  out += t.end();
  return { out, t };
}

const BLOATED = sheetXml({
  dimension: 'A1:XFD1048576',
  rows:
    '\n  ' +
    row(1, [cell({ ref: 'A1', v: '1' }), cell({ ref: 'B1', t: 'inlineStr', inline: 'x &amp; y' }), cell({ ref: 'Z1', s: 1 })], 'spans="1:26"') +
    '\n  ' +
    row(2, []) +
    '\n  ' +
    row(3, [cell({ ref: 'A3', s: 1 }), cell({ ref: 'C3', f: 'A1*2', v: '2' }), '<c r="F3" s="1"></c>', '<c r="XFD3" s="1">\n</c>'], 'spans="1:16384"') +
    '\n  ' +
    row(4, [cell({ ref: 'A4', s: 1 })], 'hidden="1"') +
    '\n  ' +
    row(5, [cell({ ref: 'A5', s: 1 }), cell({ ref: 'XFD5', s: 1 })], 'spans="1:16384" s="1" customFormat="1"') +
    '\n  ' +
    row(1048576, [cell({ ref: 'A1048576', s: 1 })]) +
    '\n',
  after:
    '<conditionalFormatting sqref="A1:XFD1048576"><cfRule type="expression" dxfId="0" priority="1"><formula>A1&gt;0</formula></cfRule></conditionalFormatting>' +
    '<dataValidations count="1"><dataValidation type="whole" sqref="C1:C1048576"><formula1>0</formula1></dataValidation></dataValidations>' +
    '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting><x14:cfRule type="dataBar" id="{1}"/><xm:sqref>A1:A1048576</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>',
});

describe('SheetAnalyzer', () => {
  it('finds the true data extent and counts empty cells', () => {
    const s = analyze(BLOATED);
    expect(s.declaredRows).toBe(1048576);
    expect(s.lastDataRow).toBe(3);
    expect(s.maxDataCol).toBe(3);
    expect(s.valuedCells).toBe(3);
    expect(s.trailingRows).toBe(3);
    expect(s.trailingHiddenRows).toBe(1);
  });
});

describe('SheetTransformer', () => {
  const scan = analyze(BLOATED);
  const plan = planSheet(scan, DEFAULT_RULES);

  it('applies every planned edit and nothing else', () => {
    const { out, t } = transform(BLOATED, plan);
    expect(out).toContain('<dimension ref="A1:C3"/>');
    expect(out).not.toContain('spans=');
    expect(out).not.toContain('Z1');
    expect(out).not.toContain('XFD3');
    expect(out).not.toContain('A1048576"');
    expect(out).toContain('<row r="4" hidden="1"/>'); // hidden trailing row kept, cells dropped
    expect(out).not.toContain('r="5"');
    expect(out).toContain('<c r="A3" s="1"/>'); // empty styled cell inside used area kept
    expect(out).toContain('<c r="C3"><f>A1*2</f><v>2</v></c>');
    expect(out).toContain('<c r="B1" t="inlineStr"><is><t>x &amp; y</t></is></c>');
    expect(out).toContain('<row r="2"/>'); // blank row inside the data kept
    expect(out).toContain('sqref="A1:C3"');
    expect(out).toContain('sqref="C1:C3"');
    expect(out).toContain('<xm:sqref>A1:A3</xm:sqref>');
    expect(out).toContain('<formula>A1&gt;0</formula>');
    expect(t.stats.rowsRemoved).toBe(2);
    expect(t.stats.hiddenRowsKept).toBe(1);
    expect(t.stats.sqrefsTrimmed).toBe(3);
  });

  it('produces identical output for every chunk size', () => {
    const reference = transform(BLOATED, plan).out;
    for (let chunk = 1; chunk <= 64; chunk++) {
      expect(transform(BLOATED, plan, chunk).out, `chunk=${chunk}`).toBe(reference);
    }
  });

  it('keeps valued cells identical (analyzer digest) for every chunk size', () => {
    for (const chunk of [1, 3, 7, 50, 1000]) {
      const after = analyze(transform(BLOATED, plan, chunk).out);
      expect(after.valuedDigest).toBe(scan.valuedDigest);
      expect(after.outsideDigest).toBe(scan.outsideDigest);
    }
  });

  it('is the identity when every rule is off', () => {
    const off = planSheet(scan, {
      ...DEFAULT_RULES,
      TRAILING_EMPTY_ROWS: false,
      EMPTY_STYLED_CELLS: false,
      ROW_SPANS: false,
      DIMENSION: false,
      RANGE_TRIMMING: false,
    });
    expect(transform(BLOATED, off).out).toBe(BLOATED);
  });

  it('refuses to drop a row that contains data', () => {
    const bad: SheetPlan = { ...plan, rowLimit: 1 };
    expect(() => transform(BLOATED, bad)).toThrow(IntegrityError);
  });

  it('handles implicit row and cell indices', () => {
    const xml = sheetXml({
      rows: '<row><c><v>1</v></c><c s="1"/><c s="1"/><c s="1"/><c s="1"/></row><row><c s="1"/></row><row/>',
    });
    const s = analyze(xml);
    expect(s.lastDataRow).toBe(1);
    expect(s.maxDataCol).toBe(1);
    const { out } = transform(xml, planSheet(s, DEFAULT_RULES));
    expect(out).toContain('<sheetData><row><c><v>1</v></c><c s="1"/><c s="1"/></row></sheetData>');
  });

  it('keeps hidden trailing rows only when unused rows are not hidden by default', () => {
    const xml = sheetXml({
      sheetFormatPr: '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>',
      rows: row(1, [cell({ ref: 'A1', v: '1' })]) + row(2, [cell({ ref: 'A2', s: 1 })], 'hidden="1"'),
    });
    const { out } = transform(xml, planSheet(analyze(xml), DEFAULT_RULES));
    expect(out).not.toContain('r="2"');
  });
});
