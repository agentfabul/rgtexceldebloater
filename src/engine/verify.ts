import { createHash } from 'node:crypto';
import { loadPackage, parseRelationships, sourcePartOfRels } from './opc/package.js';
import { styleReferenceErrors } from './parts/styles.js';
import { SheetAnalyzer, type SheetScan } from './sheet/analyze.js';
import type { VerificationReport } from './types.js';
import { wellFormedError } from './xml/wellformed.js';
import { ZipReader } from './zip/reader.js';
import { forEachTextChunk } from './zip/text.js';

export type ExpectedEntry =
  | { name: string; kind: 'directory' }
  | { name: string; kind: 'copied'; sha256: string }
  | { name: string; kind: 'sheet'; original: SheetScan; inputSha256: string; outputSha256: string }
  | { name: string; kind: 'replaced'; text: string; isStyles: boolean };

export interface VerifyArgs {
  outputPath: string;
  expected: ExpectedEntry[];
  droppedParts: string[];
  onBytes?: (bytes: number) => void;
}

function describe(err: unknown): string {
  return err instanceof Error ? err.message : String(err);
}

/**
 * Independently re-reads the output archive and proves that:
 *  1. every valued cell (reference, attributes, value, formula) of every sheet is identical,
 *     and everything outside sheetData is identical apart from the allowed attribute edits;
 *  2. every part the tool did not intend to change is byte-identical;
 *  3. the output is a valid workbook package (zip, CRCs, content types, relationships, XML).
 */
export async function verifyOutput(args: VerifyArgs): Promise<VerificationReport> {
  const report: VerificationReport = {
    passed: false,
    sheetsCompared: 0,
    valuedCellsCompared: 0,
    partsByteIdentical: 0,
    partsModified: [],
    partsRemoved: [...args.droppedParts],
    failures: [],
  };
  const fail = (msg: string): void => {
    report.failures.push(msg);
  };

  let out: ZipReader;
  try {
    out = await ZipReader.open(args.outputPath);
  } catch (err) {
    fail(`Output is not a readable zip: ${describe(err)}`);
    return report;
  }

  try {
    const actualNames = out.entries.map((e) => e.name);
    const expectedNames = args.expected.map((e) => e.name);
    if (actualNames.join('\n') !== expectedNames.join('\n')) {
      fail('Output entry list differs from the planned entry list.');
    }

    for (const exp of args.expected) {
      const entry = out.find(exp.name);
      if (!entry) {
        fail(`Missing part in output: ${exp.name}`);
        continue;
      }
      try {
        switch (exp.kind) {
          case 'directory':
            break;
          case 'copied': {
            const h = createHash('sha256');
            for await (const c of out.chunks(entry)) {
              h.update(c);
              args.onBytes?.(c.length);
            }
            if (h.digest('hex') !== exp.sha256) fail(`Part changed unexpectedly: ${exp.name}`);
            else report.partsByteIdentical++;
            break;
          }
          case 'sheet': {
            const analyzer = new SheetAnalyzer(exp.name);
            await forEachTextChunk(out, entry, (text, raw) => {
              analyzer.write(text, raw.length);
              args.onBytes?.(raw.length);
            });
            const scan = analyzer.finish();
            report.sheetsCompared++;
            if (scan.valuedCells !== exp.original.valuedCells || scan.valuedDigest !== exp.original.valuedDigest) {
              fail(`Cell values or formulas differ in ${exp.name} (${exp.original.valuedCells} cells before, ${scan.valuedCells} after).`);
            } else {
              report.valuedCellsCompared += scan.valuedCells;
            }
            if (scan.outsideDigest !== exp.original.outsideDigest) {
              fail(`Sheet structure outside the cell data changed in ${exp.name}.`);
            }
            if (exp.inputSha256 === exp.outputSha256) report.partsByteIdentical++;
            else report.partsModified.push(exp.name);
            break;
          }
          case 'replaced': {
            const text = await out.readText(entry);
            if (text !== exp.text) fail(`Rewritten part does not match the planned content: ${exp.name}`);
            const wf = wellFormedError(text);
            if (wf) fail(`Rewritten part is not well-formed XML: ${exp.name}: ${wf}`);
            if (exp.isStyles) for (const e of styleReferenceErrors(text)) fail(`styles: ${e}`);
            report.partsModified.push(exp.name);
            break;
          }
        }
      } catch (err) {
        fail(`Cannot verify ${exp.name}: ${describe(err)}`);
      }
    }

    // Package-level validity: skeleton parses and nothing points at a removed part.
    try {
      const pkg = await loadPackage(out);
      if (pkg.sheets.length === 0) fail('Output workbook has no sheets.');
      const dropped = new Set(args.droppedParts.map((p) => p.toLowerCase()));
      for (const o of pkg.overrides) {
        if (dropped.has(o.partName.replace(/^\//, '').toLowerCase())) fail(`Content type still declared for removed part ${o.partName}`);
      }
      for (const e of out.entries) {
        if (!e.name.toLowerCase().endsWith('.rels')) continue;
        const rels = parseRelationships(await out.readText(e), sourcePartOfRels(e.name));
        for (const r of rels) {
          if (!r.external && dropped.has(r.part.toLowerCase())) fail(`${e.name} still references removed part ${r.part}`);
        }
      }
    } catch (err) {
      fail(`Output is not a valid workbook package: ${describe(err)}`);
    }
  } finally {
    out.close();
  }

  report.passed = report.failures.length === 0;
  return report;
}
