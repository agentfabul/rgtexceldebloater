import { createHash } from 'node:crypto';
import { rmSync, statSync } from 'node:fs';
import { resolve } from 'node:path';
import { IntegrityError, UnsupportedFileError } from './errors.js';
import { loadPackage, relTypeIs, type PackageInfo, type SheetInfo } from './opc/package.js';
import { planPackageEdits } from './parts/packageEdits.js';
import { findRangesAtRisk, type SheetBoundary } from './risk.js';
import { DEFAULT_RULES, resolveRules, type RuleOptions } from './rules.js';
import { SheetAnalyzer, type SheetScan } from './sheet/analyze.js';
import { estimateRemovableCells, planSheet, type SheetPlan } from './sheet/plan.js';
import { SheetTransformer } from './sheet/transform.js';
import type {
  DebloatResult,
  EngineHooks,
  EnginePhase,
  PartSize,
  SheetAnalysis,
  SheetResult,
  WorkbookAnalysis,
} from './types.js';
import { verifyOutput, type ExpectedEntry } from './verify.js';
import { assertWorkbookSignature } from './validate.js';
import { indexToCol } from './xml/refs.js';
import { ZipReader, type ZipEntry } from './zip/reader.js';
import { forEachTextChunk } from './zip/text.js';
import { ZipWriter } from './zip/writer.js';

interface SheetRef {
  info: SheetInfo;
  entry: ZipEntry;
}

interface Scanned {
  reader: ZipReader;
  pkg: PackageInfo;
  sheets: SheetRef[];
  scans: Map<string, SheetScan>;
}

/** Phase weights used to compute an overall 0..1 progress value. */
const PHASES: Record<EnginePhase, [number, number]> = {
  analyzing: [0, 0.4],
  processing: [0.4, 0.8],
  verifying: [0.8, 1],
};

function progressReporter(hooks: EngineHooks | undefined, phase: EnginePhase, totalBytes: number, analysisOnly = false) {
  let done = 0;
  let lastEmit = -1;
  const [lo, hi] = analysisOnly ? [0, 1] : PHASES[phase];
  const emit = (fraction: number): void => {
    if (!hooks?.onProgress) return;
    const f = Math.min(1, Math.max(0, fraction));
    if (f - lastEmit < 0.005 && f < 1) return;
    lastEmit = f;
    hooks.onProgress({ phase, phaseFraction: f, overall: lo + (hi - lo) * f });
  };
  emit(0);
  return {
    add(bytes: number): void {
      done += bytes;
      emit(totalBytes > 0 ? done / totalBytes : 1);
    },
    complete(): void {
      emit(1);
    },
  };
}

function worksheetRefs(reader: ZipReader, pkg: PackageInfo): SheetRef[] {
  const refs: SheetRef[] = [];
  for (const info of pkg.sheets) {
    if (!info.part) continue; // chartsheets, dialog sheets, macro sheets are left untouched
    const entry = reader.find(info.part);
    if (entry) refs.push({ info, entry });
  }
  return refs;
}

async function scanSheet(reader: ZipReader, entry: ZipEntry, onBytes: (n: number) => void): Promise<SheetScan> {
  const analyzer = new SheetAnalyzer(entry.name);
  await forEachTextChunk(reader, entry, (text, raw) => {
    analyzer.write(text, raw.length);
    onBytes(raw.length);
  });
  return analyzer.finish();
}

async function openAndScan(inputPath: string, hooks: EngineHooks | undefined, analysisOnly: boolean): Promise<Scanned> {
  await assertWorkbookSignature(inputPath);
  const reader = await ZipReader.open(inputPath);
  try {
    const pkg = await loadPackage(reader);
    const sheets = worksheetRefs(reader, pkg);
    const total = sheets.reduce((n, s) => n + s.entry.uncompressedSize, 0);
    const progress = progressReporter(hooks, 'analyzing', total, analysisOnly);
    const scans = new Map<string, SheetScan>();
    for (const s of sheets) {
      scans.set(s.entry.name, await scanSheet(reader, s.entry, (n) => progress.add(n)));
    }
    progress.complete();
    return { reader, pkg, sheets, scans };
  } catch (err) {
    reader.close();
    throw err;
  }
}

function boundaries(sc: Scanned, plans: (s: SheetRef, scan: SheetScan) => SheetPlan): SheetBoundary[] {
  return sc.sheets.map((s) => {
    const scan = sc.scans.get(s.entry.name) as SheetScan;
    const plan = plans(s, scan);
    return { sheet: s.info, rowLimit: plan.rowLimit, colLimit: plan.colLimit, autoFilterRef: scan.autoFilterRef };
  });
}

function buildAnalysis(sc: Scanned, fileBytes: number): WorkbookAnalysis {
  const sheets: SheetAnalysis[] = sc.sheets.map((s) => {
    const scan = sc.scans.get(s.entry.name) as SheetScan;
    return {
      name: s.info.name,
      part: s.entry.name,
      state: s.info.state,
      declaredRows: scan.declaredRows,
      dimension: scan.dimensionRef,
      rowElements: scan.rowElements,
      lastDataRow: scan.lastDataRow,
      lastDataColumn: scan.maxDataCol > 0 ? indexToCol(scan.maxDataCol) : null,
      rowsWithData: scan.dataRowCount,
      valuedCells: scan.valuedCells,
      emptyCells: scan.emptyCells,
      trailingEmptyRows: scan.trailingRows,
      trailingHiddenRows: scan.trailingHiddenRows,
      removableEmptyCells: estimateRemovableCells(scan),
      rowsWithSpans: scan.rowsWithSpans,
      xmlBytes: scan.xmlBytes,
      compressedBytes: s.entry.compressedSize,
      hidesUnusedRows: scan.zeroHeight,
      conditionalFormats: scan.conditionalFormats,
      dataValidations: scan.dataValidations,
      autoFilterRef: scan.autoFilterRef,
    };
  });
  const parts: PartSize[] = sc.reader.entries
    .filter((e) => !e.isDirectory)
    .map((e) => ({ name: e.name, uncompressedBytes: e.uncompressedSize, compressedBytes: e.compressedSize }));
  const totalUncompressedBytes = parts.reduce((n, p) => n + p.uncompressedBytes, 0);
  return {
    fileBytes,
    macroEnabled: sc.pkg.macroEnabled,
    totalUncompressedBytes,
    sheets,
    largestParts: [...parts].sort((a, b) => b.uncompressedBytes - a.uncompressedBytes).slice(0, 10),
    hasCalcChain: sc.pkg.workbookRels.some((r) => relTypeIs(r, 'calcChain')),
    hasThumbnail: sc.pkg.rootRels.some((r) => relTypeIs(r, 'thumbnail')),
    rangesAtRisk: findRangesAtRisk(sc.pkg.definedNames, boundaries(sc, (_s, scan) => planSheet(scan, DEFAULT_RULES))),
  };
}

/** Read-only analysis: explains why the workbook is large without changing anything. */
export async function analyzeWorkbook(inputPath: string, hooks?: EngineHooks): Promise<WorkbookAnalysis> {
  const sc = await openAndScan(inputPath, hooks, true);
  try {
    return buildAnalysis(sc, statSync(inputPath).size);
  } finally {
    sc.reader.close();
  }
}

async function transformSheet(
  reader: ZipReader,
  writer: ZipWriter,
  ref: SheetRef,
  plan: SheetPlan,
  onBytes: (n: number) => void,
): Promise<{ transformer: SheetTransformer; inputSha256: string; outputSha256: string; bytesAfter: number }> {
  const { entry } = ref;
  const transformer = new SheetTransformer(plan, entry.name);
  const inHash = createHash('sha256');
  const outHash = createHash('sha256');
  const written = await writer.addEntry(entry.name, entryMeta(entry), async (sink) => {
    const emit = async (text: string): Promise<void> => {
      if (!text) return;
      const buf = Buffer.from(text, 'utf8');
      outHash.update(buf);
      await sink.write(buf);
    };
    await forEachTextChunk(reader, entry, async (text, raw) => {
      inHash.update(raw);
      onBytes(raw.length);
      await emit(transformer.push(text));
    });
    await emit(transformer.end());
  });
  return {
    transformer,
    inputSha256: inHash.digest('hex'),
    outputSha256: outHash.digest('hex'),
    bytesAfter: written.uncompressedSize,
  };
}

async function copyEntry(reader: ZipReader, writer: ZipWriter, entry: ZipEntry, onBytes: (n: number) => void): Promise<string> {
  const hash = createHash('sha256');
  await writer.addEntry(entry.name, entryMeta(entry), async (sink) => {
    for await (const chunk of reader.chunks(entry)) {
      hash.update(chunk);
      onBytes(chunk.length);
      await sink.write(chunk);
    }
  });
  return hash.digest('hex');
}

function entryMeta(e: ZipEntry) {
  return {
    lastModFileTime: e.lastModFileTime,
    lastModFileDate: e.lastModFileDate,
    externalFileAttributes: e.externalFileAttributes,
  };
}

function buildNotices(sc: Scanned, results: SheetResult[], calcChainRemoved: boolean, rules: RuleOptions): string[] {
  const notices: string[] = [];
  for (const r of results) {
    const scan = sc.scans.get(r.part) as SheetScan;
    if (scan.zeroHeight && r.rowsRemoved > 0) {
      notices.push(`"${r.name}" hides unused rows by default, so the removed rows below the data will appear hidden in Excel.`);
    }
    if (r.hiddenRowsKept > 0) {
      notices.push(`"${r.name}": ${r.hiddenRowsKept} hidden rows below the data were kept (without their empty cells) so they stay hidden.`);
    }
  }
  if (calcChainRemoved) {
    notices.push('Excel may ask to save changes when you first close the file, because it rebuilds its calculation cache.');
  }
  if (rules.METADATA) {
    notices.push('Metadata cleanup was enabled: the preview thumbnail and unused named cell styles were removed.');
  }
  return notices;
}

/**
 * Writes a debloated copy of `inputPath` to `outputPath`, then verifies it.
 * The input file is only ever opened for reading. If verification fails the output
 * file is deleted and an IntegrityError is thrown.
 */
export async function debloatWorkbook(
  inputPath: string,
  outputPath: string,
  rulesInput?: Partial<RuleOptions>,
  hooks?: EngineHooks,
): Promise<DebloatResult> {
  const started = Date.now();
  if (resolve(inputPath).toLowerCase() === resolve(outputPath).toLowerCase()) {
    throw new UnsupportedFileError('The output path must be different from the input file (the original is never modified).');
  }
  const rules = resolveRules(rulesInput);
  const inputBytes = statSync(inputPath).size;
  const sc = await openAndScan(inputPath, hooks, false);
  const { reader, pkg } = sc;
  let writer: ZipWriter | undefined;
  try {
    const analysis = buildAnalysis(sc, inputBytes);
    const edits = await planPackageEdits(reader, pkg, rules);
    const plans = new Map<string, SheetPlan>();
    for (const s of sc.sheets) plans.set(s.entry.name, planSheet(sc.scans.get(s.entry.name) as SheetScan, rules));
    const bySheetEntry = new Map(sc.sheets.map((s) => [s.entry.name, s]));

    writer = ZipWriter.create(outputPath);
    const expected: ExpectedEntry[] = [];
    const sheetResults: SheetResult[] = [];
    const totalIn = reader.entries.reduce((n, e) => n + (edits.dropParts.has(e.name) ? 0 : e.uncompressedSize), 0);
    const processing = progressReporter(hooks, 'processing', totalIn);

    for (const entry of reader.entries) {
      if (edits.dropParts.has(entry.name)) continue;
      if (entry.isDirectory) {
        writer.addDirectory(entry.name, entryMeta(entry));
        expected.push({ name: entry.name, kind: 'directory' });
        continue;
      }
      const replacement = edits.replacements.get(entry.name);
      const sheet = bySheetEntry.get(entry.name);
      if (replacement !== undefined) {
        await writer.addBuffer(entry.name, entryMeta(entry), replacement);
        processing.add(entry.uncompressedSize);
        const isStyles = pkg.workbookRels.some((r) => relTypeIs(r, 'styles') && r.part.toLowerCase() === entry.name.toLowerCase());
        expected.push({ name: entry.name, kind: 'replaced', text: replacement, isStyles });
      } else if (sheet) {
        const plan = plans.get(entry.name) as SheetPlan;
        const scan = sc.scans.get(entry.name) as SheetScan;
        const t = await transformSheet(reader, writer, sheet, plan, (n) => processing.add(n));
        expected.push({ name: entry.name, kind: 'sheet', original: scan, inputSha256: t.inputSha256, outputSha256: t.outputSha256 });
        const st = t.transformer.stats;
        sheetResults.push({
          name: sheet.info.name,
          part: entry.name,
          rowsRemoved: st.rowsRemoved,
          hiddenRowsKept: st.hiddenRowsKept,
          cellsRemoved: st.cellsRemoved,
          spansRemoved: st.spansRemoved,
          rangesTrimmed: st.sqrefsTrimmed,
          dimensionBefore: scan.dimensionRef,
          dimensionAfter: st.dimensionRewritten ? plan.newDimensionRef : scan.dimensionRef,
          xmlBytesBefore: entry.uncompressedSize,
          xmlBytesAfter: t.bytesAfter,
        });
      } else {
        const sha256 = await copyEntry(reader, writer, entry, (n) => processing.add(n));
        expected.push({ name: entry.name, kind: 'copied', sha256 });
      }
    }
    writer.finish();
    processing.complete();

    const outputBytes = statSync(outputPath).size;
    const verifying = progressReporter(hooks, 'verifying', expected.reduce((n, e) => {
      const entry = reader.find(e.name);
      return n + (e.kind === 'copied' || e.kind === 'sheet' ? (entry?.uncompressedSize ?? 0) : 0);
    }, 0));
    const verification = await verifyOutput({
      outputPath,
      expected,
      droppedParts: [...edits.dropParts],
      onBytes: (n) => verifying.add(n),
    });
    verifying.complete();
    if (!verification.passed) throw new IntegrityError(verification.failures);

    const rangesAtRisk = findRangesAtRisk(pkg.definedNames, boundaries(sc, (s) => plans.get(s.entry.name) as SheetPlan));
    const savedBytes = inputBytes - outputBytes;
    return {
      rules,
      inputBytes,
      outputBytes,
      savedBytes,
      savedPercent: inputBytes > 0 ? Math.round((savedBytes / inputBytes) * 10000) / 100 : 0,
      sheets: sheetResults,
      calcChainRemoved: edits.calcChainRemoved,
      thumbnailRemoved: edits.thumbnailRemoved,
      printerSettingsRemoved: edits.printerSettingsRemoved,
      namedStylesRemoved: edits.namedStylesRemoved,
      analysis,
      verification,
      rangesAtRisk,
      notices: buildNotices(sc, sheetResults, edits.calcChainRemoved, rules),
      durationMs: Date.now() - started,
    };
  } catch (err) {
    writer?.close();
    rmSync(outputPath, { force: true });
    throw err;
  } finally {
    reader.close();
  }
}
