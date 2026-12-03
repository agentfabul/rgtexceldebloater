import { debloatWorkbook } from '../src/engine/index.js';

/** Runs one debloat in a fresh process and prints timing + peak memory as JSON. */
const [input, output] = process.argv.slice(2);
if (!input || !output) {
  console.error('usage: debloat-once <in> <out>');
  process.exit(2);
}
let peakHeap = 0;
const sampler = setInterval(() => {
  peakHeap = Math.max(peakHeap, process.memoryUsage().heapUsed);
}, 50);
const started = process.hrtime.bigint();
const result = await debloatWorkbook(input, output);
const ms = Number(process.hrtime.bigint() - started) / 1e6;
clearInterval(sampler);
console.log(
  JSON.stringify({
    ms,
    peakRssBytes: process.resourceUsage().maxRSS * 1024,
    peakHeapBytes: peakHeap,
    inputBytes: result.inputBytes,
    outputBytes: result.outputBytes,
    savedPercent: result.savedPercent,
    xmlBytes: result.analysis.sheets.reduce((n, s) => n + s.xmlBytes, 0),
    emptyCellsRemoved: result.sheets.reduce((n, s) => n + s.cellsRemoved, 0),
    rowsRemoved: result.sheets.reduce((n, s) => n + s.rowsRemoved, 0),
    valuedCellsVerified: result.verification.valuedCellsCompared,
    verified: result.verification.passed,
  }),
);
