import { createHash } from 'node:crypto';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { SheetAnalyzer } from '../src/engine/sheet/analyze.js';
import { verifyOutput, type ExpectedEntry } from '../src/engine/verify.js';
import { tempDir, type TempDir } from './helpers/xlsx.js';
import { buildFixture } from './fixtures.js';

let dir: TempDir;
beforeAll(() => {
  dir = tempDir();
});
afterAll(() => dir.cleanup());

const SHEET = 'xl/worksheets/sheet1.xml';

/** Builds the "expected" plan for an unchanged copy of `input`, then verifies `tampered` against it. */
async function verifyTampered(tamper: (files: Record<string, Uint8Array>) => void) {
  const input = unzipSync(buildFixture('hiddenAndNames'));
  const analyzer = new SheetAnalyzer(SHEET);
  const sheetText = strFromU8(input[SHEET] as Uint8Array);
  analyzer.write(sheetText, sheetText.length);
  const original = analyzer.finish();
  const expected: ExpectedEntry[] = Object.entries(input).map(([name, data]) =>
    name === SHEET
      ? { name, kind: 'sheet', original, inputSha256: 'x', outputSha256: 'y' }
      : { name, kind: 'copied', sha256: createHash('sha256').update(data).digest('hex') },
  );
  const files = { ...input };
  tamper(files);
  const outPath = dir.file(`tampered-${Math.random().toString(36).slice(2)}.xlsx`, zipSync(files));
  return verifyOutput({ outputPath: outPath, expected, droppedParts: [] });
}

const editSheet = (files: Record<string, Uint8Array>, edit: (xml: string) => string): void => {
  files[SHEET] = strToU8(edit(strFromU8(files[SHEET] as Uint8Array)));
};

describe('verifyOutput', () => {
  it('passes an untouched copy', async () => {
    const report = await verifyTampered(() => {});
    expect(report.failures).toEqual([]);
    expect(report.passed).toBe(true);
  });

  it('fails when a cell value changes', async () => {
    const report = await verifyTampered((f) => editSheet(f, (x) => x.replace('<v>2</v>', '<v>3</v>')));
    expect(report.passed).toBe(false);
    expect(report.failures.join()).toMatch(/Cell values or formulas differ/);
  });

  it('fails when a formula changes', async () => {
    const report = await verifyTampered((f) => editSheet(f, (x) => x.replace('<f>A2*2</f>', '<f>A2*3</f>')));
    expect(report.failures.join()).toMatch(/Cell values or formulas differ/);
  });

  it('fails when a valued cell is removed', async () => {
    const report = await verifyTampered((f) => editSheet(f, (x) => x.replace('<c r="A5"><v>5</v></c>', '')));
    expect(report.failures.join()).toMatch(/Cell values or formulas differ/);
  });

  it('fails when merged cells change', async () => {
    const report = await verifyTampered((f) => editSheet(f, (x) => x.replace('A1:B1', 'A1:C1')));
    expect(report.failures.join()).toMatch(/structure outside the cell data changed/);
  });

  it('fails when an untouched part changes', async () => {
    const report = await verifyTampered((f) => {
      f['xl/sharedStrings.xml'] = strToU8(strFromU8(f['xl/sharedStrings.xml'] as Uint8Array).replace('hello', 'hellO'));
    });
    expect(report.failures.join()).toMatch(/Part changed unexpectedly: xl\/sharedStrings\.xml/);
  });

  it('fails when the output is not well-formed', async () => {
    const report = await verifyTampered((f) => editSheet(f, (x) => x.replace('</sheetData>', '')));
    expect(report.passed).toBe(false);
  });
});
