import { readFileSync } from 'node:fs';
import { afterAll, beforeAll, describe, expect, it } from 'vitest';
import { debloatWorkbook, RULE_IDS, type RuleOptions } from '../src/engine/index.js';
import { valuedCells } from './helpers/extract.js';
import { buildXlsx, cell, row, sheetXml, tempDir, type TempDir } from './helpers/xlsx.js';
import { buildFixture, fixtures } from './fixtures.js';

let dir: TempDir;
beforeAll(() => {
  dir = tempDir();
});
afterAll(() => dir.cleanup());

/** Small deterministic PRNG (mulberry32) so failures are reproducible from the seed. */
function prng(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

const COLS = ['A', 'B', 'C', 'D', 'H', 'Z', 'AA', 'BZ', 'XFC', 'XFD'];

function randomSheet(rand: () => number): string {
  const pick = <T>(xs: T[]): T => xs[Math.floor(rand() * xs.length)] as T;
  const rows: string[] = [];
  let r = 0;
  const nRows = 1 + Math.floor(rand() * 40);
  for (let i = 0; i < nRows; i++) {
    r += 1 + Math.floor(rand() * (rand() < 0.1 ? 5000 : 3));
    if (r > 1_048_576) break;
    const cells: string[] = [];
    const used = new Set<string>();
    const n = Math.floor(rand() * 6);
    const cols = Array.from({ length: n }, () => pick(COLS)).filter((c) => !used.has(c) && used.add(c));
    cols.sort((a, b) => a.length - b.length || a.localeCompare(b));
    for (const col of cols) {
      const ref = `${col}${r}`;
      const kind = rand();
      if (kind < 0.25) cells.push(cell({ ref, v: String(Math.floor(rand() * 1000)) }));
      else if (kind < 0.35) cells.push(cell({ ref, f: `A${r}+1`, v: '1' }));
      else if (kind < 0.4) cells.push(cell({ ref, t: 'inlineStr', inline: 'txt &lt;x&gt;' }));
      else if (kind < 0.45) cells.push(`<c r="${ref}" s="1"></c>`);
      else cells.push(cell({ ref, s: 1 }));
    }
    const attrs = [rand() < 0.5 ? 'spans="1:16384"' : '', rand() < 0.15 ? 'hidden="1"' : '', rand() < 0.2 ? 's="1" customFormat="1"' : '']
      .filter(Boolean)
      .join(' ');
    rows.push(row(r, cells, attrs));
  }
  const cf = rand() < 0.5 ? '<conditionalFormatting sqref="A1:XFD1048576 C3"><cfRule type="expression" dxfId="0" priority="1"><formula>A1&gt;1</formula></cfRule></conditionalFormatting>' : '';
  return sheetXml({
    dimension: 'A1:XFD1048576',
    sheetFormatPr: rand() < 0.3 ? '<sheetFormatPr defaultRowHeight="15" zeroHeight="1"/>' : undefined,
    rows: rows.join(rand() < 0.3 ? '\n  ' : ''),
    after: cf,
  });
}

function randomRules(rand: () => number): Partial<RuleOptions> {
  return Object.fromEntries(RULE_IDS.map((id) => [id, rand() < 0.8])) as Partial<RuleOptions>;
}

async function roundTrip(input: Uint8Array, name: string, rules: Partial<RuleOptions>): Promise<Uint8Array> {
  const inPath = dir.file(`${name}.xlsx`, input);
  const outPath = dir.file(`${name}_out.xlsx`);
  await debloatWorkbook(inPath, outPath, rules);
  return new Uint8Array(readFileSync(outPath));
}

describe('property: the set of valued cells is identical before and after', () => {
  for (const name of Object.keys(fixtures) as (keyof typeof fixtures)[]) {
    it(`fixture ${name}`, async () => {
      const input = buildFixture(name);
      const output = await roundTrip(input, `prop-${name}`, { METADATA: true });
      expect(valuedCells(output)).toEqual(valuedCells(input));
    }, 120_000);
  }

  it('200 random workbooks with random rule toggles', async () => {
    for (let seed = 1; seed <= 200; seed++) {
      const rand = prng(seed);
      const nSheets = 1 + Math.floor(rand() * 3);
      const input = buildXlsx({
        sharedStrings: ['s'],
        calcChain: rand() < 0.5,
        sheets: Array.from({ length: nSheets }, (_, i) => ({ name: `S${i + 1}`, xml: randomSheet(rand) })),
      });
      const output = await roundTrip(input, `rand-${seed}`, randomRules(rand));
      expect(valuedCells(output), `seed ${seed}`).toEqual(valuedCells(input));
    }
  }, 300_000);
});
