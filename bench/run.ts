import { execFileSync } from 'node:child_process';
import { existsSync, mkdirSync, rmSync, statSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { fileURLToPath } from 'node:url';
import { generateLargeFixture } from './generate.js';

const MB = 1024 * 1024;
const here = dirname(fileURLToPath(import.meta.url));
const outDir = join(here, '..', '..', 'bench', 'out');
const input = join(outDir, 'large.xlsx');
const output = join(outDir, 'large_debloated.xlsx');

mkdirSync(outDir, { recursive: true });
if (!existsSync(input) || process.argv.includes('--regen')) {
  console.log('Generating large fixture (one-time)...');
  const t = Date.now();
  const stats = await generateLargeFixture(input);
  console.log(
    `  ${(statSync(input).size / MB).toFixed(2)} MB zip, ${(stats.sheetXmlBytes / MB).toFixed(0)} MB bloated sheet XML, ` +
      `${(stats.emptyCells / 1e6).toFixed(1)}M empty styled cells (${((Date.now() - t) / 1000).toFixed(1)} s)`,
  );
}
rmSync(output, { force: true });

console.log('Debloating in a fresh process...');
const raw = execFileSync(process.execPath, [join(here, 'debloat-once.js'), input, output], { encoding: 'utf8' });
const r = JSON.parse(raw.trim().split('\n').at(-1) as string) as Record<string, number | boolean>;
const num = (k: string): number => r[k] as number;

const rows: [string, string, string][] = [
  ['Input size', `${(num('inputBytes') / MB).toFixed(2)} MB`, ''],
  ['Sheet XML (uncompressed)', `${(num('xmlBytes') / MB).toFixed(0)} MB`, ''],
  ['Output size', `${(num('outputBytes') / MB).toFixed(3)} MB`, ''],
  ['Saved', `${num('savedPercent')} %`, num('savedPercent') > 95 ? 'PASS (> 95 %)' : 'FAIL (> 95 %)'],
  ['Duration', `${(num('ms') / 1000).toFixed(1)} s`, num('ms') < 60_000 ? 'PASS (< 60 s)' : 'FAIL (< 60 s)'],
  ['Peak RSS', `${(num('peakRssBytes') / MB).toFixed(0)} MB`, num('peakRssBytes') < 500 * MB ? 'PASS (< 500 MB)' : 'FAIL (< 500 MB)'],
  ['Peak JS heap', `${(num('peakHeapBytes') / MB).toFixed(0)} MB`, ''],
  ['Rows removed', String(num('rowsRemoved')), ''],
  ['Empty cells removed', String(num('emptyCellsRemoved')), ''],
  ['Valued cells verified', String(num('valuedCellsVerified')), r['verified'] ? 'PASS (identical)' : 'FAIL'],
];
console.log('');
for (const [k, v, s] of rows) console.log(`${k.padEnd(26)} ${v.padStart(14)}   ${s}`);
const failed = rows.some(([, , s]) => s.startsWith('FAIL'));
process.exitCode = failed ? 1 : 0;
