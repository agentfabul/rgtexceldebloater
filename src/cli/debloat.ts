#!/usr/bin/env node
import { existsSync } from 'node:fs';
import { basename } from 'node:path';
import { parseArgs } from 'node:util';
import {
  DebloatError,
  RULES,
  analyzeWorkbook,
  assertSupportedExtension,
  debloatWorkbook,
  type DebloatResult,
  type ProgressEvent,
  type RuleId,
  type RuleOptions,
  type WorkbookAnalysis,
} from '../engine/index.js';

const FLAG_FOR_RULE: Record<RuleId, string> = {
  TRAILING_EMPTY_ROWS: 'trailing-rows',
  EMPTY_STYLED_CELLS: 'styled-cells',
  ROW_SPANS: 'spans',
  DIMENSION: 'dimension',
  RANGE_TRIMMING: 'ranges',
  CALC_CHAIN: 'calc-chain',
  METADATA: 'metadata',
};

const USAGE = `Usage:
  debloat <input.xlsx|xlsm> <output.xlsx|xlsm> [options]
  debloat --analyze <input.xlsx|xlsm> [--json]

Shrinks a bloated workbook; every value, formula and format is preserved and verified.

Options:
  --analyze            Only analyse the file (nothing is written)
  --json               Print the full report as JSON
  --force              Overwrite the output file if it exists
${RULES.map((r) => `  --${r.defaultEnabled ? 'no-' : ''}${FLAG_FOR_RULE[r.id].padEnd(17)}${r.defaultEnabled ? 'Disable' : 'Enable'}: ${r.title}${r.warning ? ' (see warning)' : ''}`).join('\n')}
  -h, --help           Show this help
`;

function formatBytes(n: number): string {
  if (n < 1024) return `${n} B`;
  if (n < 1024 * 1024) return `${(n / 1024).toFixed(1)} KB`;
  return `${(n / (1024 * 1024)).toFixed(2)} MB`;
}

function progressPrinter(): (e: ProgressEvent) => void {
  if (!process.stderr.isTTY) return () => {};
  return (e) => {
    const pct = Math.round(e.overall * 100);
    process.stderr.write(`\r${e.phase.padEnd(10)} ${String(pct).padStart(3)}%`);
    if (e.overall >= 1) process.stderr.write('\n');
  };
}

function printAnalysis(a: WorkbookAnalysis): void {
  console.log(`File size: ${formatBytes(a.fileBytes)} (uncompressed ${formatBytes(a.totalUncompressedBytes)})`);
  console.log('\nSheets (declared rows vs last row with data):');
  for (const s of a.sheets) {
    console.log(
      `  ${s.name.padEnd(28)} declared ${String(s.declaredRows).padStart(8)}  data to ${String(s.lastDataRow).padStart(8)}` +
        `  empty cells ${String(s.emptyCells).padStart(9)}  xml ${formatBytes(s.xmlBytes)}`,
    );
  }
  console.log('\nLargest parts:');
  for (const p of a.largestParts.slice(0, 5)) {
    console.log(`  ${p.name.padEnd(40)} ${formatBytes(p.uncompressedBytes).padStart(10)}  (zipped ${formatBytes(p.compressedBytes)})`);
  }
  printRisks(a.rangesAtRisk);
}

function printRisks(risks: WorkbookAnalysis['rangesAtRisk']): void {
  if (risks.length === 0) return;
  console.log('\nRanges reaching beyond the trimmed area (left unchanged):');
  for (const r of risks) console.log(`  [${r.kind}] ${r.name} -> ${r.sheet}!${r.ref}: ${r.detail}`);
}

function printResult(r: DebloatResult): void {
  console.log(`\nBefore: ${formatBytes(r.inputBytes)}   After: ${formatBytes(r.outputBytes)}   Saved: ${r.savedPercent}%`);
  for (const s of r.sheets) {
    if (s.rowsRemoved + s.cellsRemoved + s.spansRemoved + s.rangesTrimmed === 0 && s.dimensionBefore === s.dimensionAfter) continue;
    console.log(
      `  ${s.name.padEnd(28)} rows -${s.rowsRemoved}  cells -${s.cellsRemoved}  spans -${s.spansRemoved}` +
        `  ranges trimmed ${s.rangesTrimmed}  dimension ${s.dimensionBefore ?? '-'} -> ${s.dimensionAfter ?? '-'}`,
    );
  }
  if (r.calcChainRemoved) console.log('  calcChain.xml removed');
  if (r.thumbnailRemoved) console.log('  thumbnail removed');
  if (r.namedStylesRemoved) console.log(`  ${r.namedStylesRemoved} unused named styles removed`);
  for (const p of r.printerSettingsRemoved) console.log(`  ${p} removed`);
  const v = r.verification;
  console.log(
    `\nVerified: all values and formulas identical (${v.valuedCellsCompared} cells in ${v.sheetsCompared} sheets, ` +
      `${v.partsByteIdentical} parts byte-identical).`,
  );
  printRisks(r.rangesAtRisk);
  for (const n of r.notices) console.log(`Note: ${n}`);
}

async function main(argv: string[]): Promise<number> {
  const options: Record<string, { type: 'boolean'; short?: string }> = {
    analyze: { type: 'boolean' },
    json: { type: 'boolean' },
    force: { type: 'boolean' },
    help: { type: 'boolean', short: 'h' },
  };
  for (const r of RULES) options[`${r.defaultEnabled ? 'no-' : ''}${FLAG_FOR_RULE[r.id]}`] = { type: 'boolean' };
  const { values, positionals } = parseArgs({ args: argv, options, allowPositionals: true, strict: true });

  if (values['help']) {
    console.log(USAGE);
    return 0;
  }
  const [input, output] = positionals;
  if (!input || (!values['analyze'] && !output)) {
    console.error(USAGE);
    return 2;
  }
  assertSupportedExtension(input);
  if (!existsSync(input)) {
    console.error(`Input file not found: ${input}`);
    return 2;
  }

  if (values['analyze']) {
    const analysis = await analyzeWorkbook(input, { onProgress: progressPrinter() });
    if (values['json']) console.log(JSON.stringify(analysis, null, 2));
    else printAnalysis(analysis);
    return 0;
  }

  const out = output as string;
  assertSupportedExtension(out);
  if (existsSync(out) && !values['force']) {
    console.error(`Output file already exists: ${out} (use --force to overwrite)`);
    return 2;
  }
  const rules: Partial<RuleOptions> = {};
  for (const r of RULES) {
    const flag = `${r.defaultEnabled ? 'no-' : ''}${FLAG_FOR_RULE[r.id]}`;
    if (values[flag]) rules[r.id] = !r.defaultEnabled;
  }
  if (rules.METADATA) {
    const warning = RULES.find((r) => r.id === 'METADATA')?.warning;
    console.error(`Warning: ${warning}`);
  }

  console.error(`Debloating ${basename(input)} ...`);
  const result = await debloatWorkbook(input, out, rules, { onProgress: progressPrinter() });
  if (values['json']) console.log(JSON.stringify(result, null, 2));
  else printResult(result);
  console.error(`Written: ${out}`);
  return 0;
}

main(process.argv.slice(2)).then(
  (code) => {
    process.exitCode = code;
  },
  (err: unknown) => {
    if (err instanceof DebloatError) {
      console.error(`\nError [${err.code}]: ${err.message}`);
      process.exitCode = err.code === 'INTEGRITY_FAILED' ? 3 : 1;
    } else if (err instanceof Error && 'code' in err && String((err as NodeJS.ErrnoException).code).startsWith('ERR_PARSE_ARGS')) {
      console.error(`${err.message}\n\n${USAGE}`);
      process.exitCode = 2;
    } else {
      console.error(err);
      process.exitCode = 1;
    }
  },
);
