import { readFileSync, existsSync, writeFileSync } from 'node:fs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { strToU8, zipSync } from 'fflate';
import {
  CorruptFileError,
  PasswordProtectedError,
  UnsupportedFileError,
  analyzeWorkbook,
  assertSupportedExtension,
  debloatWorkbook,
  type DebloatResult,
  type ProgressEvent,
} from '../src/engine/index.js';
import { partContents, valuedCells } from './helpers/extract.js';
import { tempDir, readZip, zipText, VBA_BYTES, type TempDir } from './helpers/xlsx.js';
import { buildFixture, fixtures } from './fixtures.js';

let dir: TempDir;
beforeAll(() => {
  dir = tempDir();
});
afterAll(() => dir.cleanup());

async function run(name: keyof typeof fixtures, rules = {}): Promise<{ input: Uint8Array; output: Uint8Array; result: DebloatResult }> {
  const input = buildFixture(name);
  const inPath = dir.file(`${name}.xlsx`, input);
  const outPath = dir.file(`${name}-${Math.random().toString(36).slice(2)}_debloated.xlsx`);
  const result = await debloatWorkbook(inPath, outPath, rules);
  expect(Buffer.from(readFileSync(inPath)).equals(Buffer.from(input))).toBe(true); // original untouched
  return { input, output: new Uint8Array(readFileSync(outPath)), result };
}

describe('debloatWorkbook', () => {
  it('removes trailing empty rows down to row 1,048,576 and keeps every value', async () => {
    const { input, output, result } = await run('trailingRowsToMax');
    expect(valuedCells(output)).toEqual(valuedCells(input));
    const sheet = zipText(readZip(output), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<dimension ref="A1:D20"/>');
    expect(sheet).not.toContain('r="1048576"');
    expect(result.sheets[0]?.rowsRemoved).toBeGreaterThan(200);
    expect(result.verification.passed).toBe(true);
  });

  it('removes empty styled cells beyond the 2-column buffer, keeps those inside', async () => {
    const { input, output, result } = await run('styledCellsToXfd');
    expect(valuedCells(output)).toEqual(valuedCells(input));
    const sheet = zipText(readZip(output), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<c r="C1" s="1"/>'); // inside the buffer (A + 2)
    expect(sheet).not.toContain('r="E1"');
    expect(sheet).not.toContain('r="XFD1"');
    expect(sheet).toContain('<dimension ref="A1:C10"/>');
    expect(result.sheets[0]?.cellsRemoved).toBe(40);
  });

  it('removes a stale calcChain together with its content type and relationship', async () => {
    const { output, result } = await run('staleCalcChain');
    const files = readZip(output);
    expect(files['xl/calcChain.xml']).toBeUndefined();
    expect(zipText(files, '[Content_Types].xml')).not.toContain('calcChain');
    expect(zipText(files, 'xl/_rels/workbook.xml.rels')).not.toContain('calcChain');
    expect(result.calcChainRemoved).toBe(true);
    expect(result.notices.join(' ')).toMatch(/ask to save/);
  });

  it('trims conditional-format and validation ranges but keeps the rules', async () => {
    const { input, output } = await run('farConditionalFormats');
    expect(valuedCells(output)).toEqual(valuedCells(input));
    const sheet = zipText(readZip(output), 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('sqref="A1:D10"');
    expect(sheet).toContain('sqref="B2:B10 H1:XFD50"'); // range starting outside the box keeps its anchor
    expect(sheet).toContain('sqref="D1:D10"');
    expect(sheet).toContain('<xm:sqref>C1:C10</xm:sqref>');
    expect(sheet.match(/<cfRule/g)).toHaveLength(2);
    expect(sheet).toContain('<formula>$A2&gt;3</formula>');
  });

  it('leaves a workbook with nothing to remove identical in content', async () => {
    const { input, output, result } = await run('nothingToRemove');
    expect(partContents(output)).toEqual(partContents(input));
    expect(result.verification.partsModified).toEqual([]);
    expect(result.rangesAtRisk).toEqual([]);
  });

  it('preserves macros in .xlsm byte-for-byte', async () => {
    const { input, output, result } = await run('macroWorkbook');
    const files = readZip(output);
    expect(Buffer.from(files['xl/vbaProject.bin'] as Uint8Array).equals(Buffer.from(VBA_BYTES))).toBe(true);
    expect(zipText(files, '[Content_Types].xml')).toContain('macroEnabled.main+xml');
    expect(zipText(files, 'xl/_rels/workbook.xml.rels')).toContain('vbaProject.bin');
    expect(valuedCells(output)).toEqual(valuedCells(input));
    expect(result.analysis.macroEnabled).toBe(true);
  });

  it('shrinks a workbook shaped like the 28 MB example by more than 95%', async () => {
    const { input, output, result } = await run('exampleShaped');
    expect(valuedCells(output)).toEqual(valuedCells(input));
    expect(result.savedPercent).toBeGreaterThan(95);
    const s2 = result.analysis.sheets.find((s) => s.name === 'Sheet2');
    expect(s2?.declaredRows).toBe(1_048_576);
    expect(s2?.lastDataRow).toBe(586);
    expect(result.analysis.sheets.find((s) => s.name === 'Sheet5')?.lastDataRow).toBe(118);
  }, 120_000);

  it('keeps hidden rows hidden, keeps blank rows inside data, and reports names at risk', async () => {
    const { input, output, result } = await run('hiddenAndNames');
    expect(valuedCells(output)).toEqual(valuedCells(input));
    const files = readZip(output);
    const sheet = zipText(files, 'xl/worksheets/sheet1.xml');
    expect(sheet).toContain('<row r="4"/>');
    expect(sheet).toContain('<row r="6" hidden="1"/>');
    expect(sheet).toContain('<row r="5000" hidden="1"/>');
    expect(sheet).not.toContain('r="7"');
    expect(sheet).toContain('<autoFilter ref="A1:C5000"/>'); // reported, never changed
    expect(sheet).toContain('<mergeCell ref="A1:B1"/>');
    expect(zipText(files, 'xl/workbook.xml')).toContain("'Names Sheet'!$A$1:$C$5000");
    const risks = result.rangesAtRisk.map((r) => `${r.kind}:${r.name}`).sort();
    expect(risks).toEqual(['autoFilter:AutoFilter', 'definedName:BigRange']);
  });

  it('removes metadata only when the METADATA rule is enabled', async () => {
    const off = await run('metadataBloat');
    expect(readZip(off.output)['docProps/thumbnail.jpeg']).toBeDefined();

    const { input, output, result } = await run('metadataBloat', { METADATA: true });
    const files = readZip(output);
    expect(files['docProps/thumbnail.jpeg']).toBeUndefined();
    expect(zipText(files, '_rels/.rels')).not.toContain('thumbnail');
    expect(files['xl/printerSettings/printerSettings1.bin']).toBeDefined(); // referenced by a sheet
    expect(files['xl/printerSettings/printerSettings2.bin']).toBeUndefined(); // unreferenced
    expect(zipText(files, '[Content_Types].xml')).not.toContain('printerSettings2');
    const styles = zipText(files, 'xl/styles.xml');
    expect(styles).toContain('<cellStyleXfs count="2">');
    expect(styles).toContain('<cellStyles count="2"><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Used" xfId="1"/></cellStyles>');
    expect(styles).toContain('borderId="1" xfId="1" applyBorder="1"');
    expect(result.namedStylesRemoved).toBe(2);
    expect(valuedCells(output)).toEqual(valuedCells(input));
  });

  it('reports progress through every phase, ending at 100%', async () => {
    const inPath = dir.file('progress.xlsx', buildFixture('staleCalcChain'));
    const events: ProgressEvent[] = [];
    await debloatWorkbook(inPath, dir.file('progress-out.xlsx'), {}, { onProgress: (e) => events.push(e) });
    expect(new Set(events.map((e) => e.phase))).toEqual(new Set(['analyzing', 'processing', 'verifying']));
    expect(events.at(-1)?.overall).toBe(1);
  });

  it('refuses to write over the input file', async () => {
    const inPath = dir.file('same.xlsx', buildFixture('staleCalcChain'));
    await expect(debloatWorkbook(inPath, inPath)).rejects.toThrow(UnsupportedFileError);
  });
});

describe('analyzeWorkbook', () => {
  it('explains why the file is large without writing anything', async () => {
    const inPath = dir.file('analyze.xlsx', buildFixture('exampleShaped'));
    const a = await analyzeWorkbook(inPath);
    expect(a.sheets).toHaveLength(10);
    expect(a.largestParts[0]?.name).toMatch(/sheet(2|5)\.xml$/);
    expect(a.sheets[1]?.removableEmptyCells).toBeGreaterThan(0);
    expect(a.hasCalcChain).toBe(true);
  }, 60_000);
});

describe('input validation', () => {
  it('accepts only .xlsx and .xlsm names', () => {
    expect(() => assertSupportedExtension('a.xlsx')).not.toThrow();
    expect(() => assertSupportedExtension('a.XLSM')).not.toThrow();
    expect(() => assertSupportedExtension('a.xls')).toThrow(UnsupportedFileError);
    expect(() => assertSupportedExtension('a.csv')).toThrow(UnsupportedFileError);
  });

  it('rejects a corrupt file', async () => {
    const p = dir.file('corrupt.xlsx', new Uint8Array(Array.from({ length: 4096 }, (_, i) => (i * 7) % 251)));
    await expect(debloatWorkbook(p, dir.file('corrupt-out.xlsx'))).rejects.toThrow(CorruptFileError);
    expect(existsSync(dir.file('corrupt-out.xlsx'))).toBe(false);
  });

  it('rejects a truncated zip', async () => {
    const full = buildFixture('staleCalcChain');
    const p = dir.file('truncated.xlsx', full.slice(0, Math.floor(full.length / 2)));
    await expect(analyzeWorkbook(p)).rejects.toThrow(CorruptFileError);
  });

  it('rejects a zip that is not a workbook', async () => {
    const p = dir.file('notbook.xlsx', zipSync({ 'hello.txt': strToU8('hi') }));
    await expect(analyzeWorkbook(p)).rejects.toThrow(CorruptFileError);
  });

  it('detects a password-protected (encrypted) workbook', async () => {
    const buf = Buffer.alloc(8192);
    Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(buf, 0);
    Buffer.from('EncryptionInfo', 'utf16le').copy(buf, 1024);
    Buffer.from('EncryptedPackage', 'utf16le').copy(buf, 1200);
    const p = dir.file('protected.xlsx');
    writeFileSync(p, buf);
    await expect(analyzeWorkbook(p)).rejects.toThrow(PasswordProtectedError);
  });

  it('rejects a legacy .xls renamed to .xlsx', async () => {
    const buf = Buffer.alloc(4096);
    Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(buf, 0);
    Buffer.from('Workbook', 'utf16le').copy(buf, 1024);
    const p = dir.file('legacy.xlsx');
    writeFileSync(p, buf);
    await expect(analyzeWorkbook(p)).rejects.toThrow(UnsupportedFileError);
  });
});
