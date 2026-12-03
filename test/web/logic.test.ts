import { describe, expect, it } from 'vitest';
import type { JobStatusView, WorkbookAnalysis } from '../../src/shared/apiTypes.js';
import { checkFile, describeParts, errorHelp, isBloated, visibleParts, workingStep } from '../../src/web/describe.js';
import { formatBytes, formatPercent, plural } from '../../src/web/format.js';
import { LocalHistoryStore, LocalSettingsStore, MAX_HISTORY, historyEntryFor, memoryStorage, type HistoryEntry } from '../../src/web/storage.js';

const MB = 1024 * 1024;

describe('format', () => {
  it('formats byte sizes without trailing zeros', () => {
    expect(formatBytes(512, 'en-US')).toBe('512 B');
    expect(formatBytes(44866, 'en-US')).toBe('43.8 KB');
    expect(formatBytes(2.86 * MB, 'en-US')).toBe('2.86 MB');
    expect(formatBytes(29205218, 'en-US')).toBe('27.9 MB');
    expect(formatBytes(500 * MB, 'en-US')).toBe('500 MB');
    expect(formatBytes(3 * 1024 * MB, 'en-US')).toBe('3 GB');
  });

  it('formats percentages and plurals', () => {
    expect(formatPercent(99.85, 'en-US')).toBe('99.85%');
    expect(formatPercent(12, 'en-US')).toBe('12%');
    expect(plural(1, 'sheet', 'sheets', 'en-US')).toBe('1 sheet');
    expect(plural(6432, 'cell', 'cells', 'en-US')).toBe('6,432 cells');
  });
});

describe('checkFile', () => {
  it('accepts .xlsx and .xlsm in any case', () => {
    expect(checkFile('a.xlsx', 10, MB)).toBeNull();
    expect(checkFile('A.XLSM', 10, MB)).toBeNull();
  });

  it('explains what to do with unsupported, empty and oversized files', () => {
    expect(checkFile('old.xls', 10, MB)).toContain('save it as .xlsx');
    expect(checkFile('bin.xlsb', 10, MB)).toContain('.xlsb');
    expect(checkFile('notes.txt', 10, MB)).toContain('not an Excel workbook');
    expect(checkFile('noext', 10, MB)).toContain('not an Excel workbook');
    expect(checkFile('a.xlsx', 0, MB)).toContain('empty');
    expect(checkFile('a.xlsx', 2 * MB, MB)).toContain('1 MB limit');
  });
});

const sheet = (name: string, part: string, over: Partial<WorkbookAnalysis['sheets'][number]> = {}) => ({
  name, part, state: 'visible', declaredRows: 50, dimension: null, rowElements: 50, lastDataRow: 50, lastDataColumn: 'H',
  rowsWithData: 50, valuedCells: 400, emptyCells: 0, trailingEmptyRows: 0, trailingHiddenRows: 0, removableEmptyCells: 0,
  rowsWithSpans: 0, xmlBytes: 4000, compressedBytes: 900, hidesUnusedRows: false, conditionalFormats: 0, dataValidations: 0,
  autoFilterRef: null, ...over,
});

describe('analysis description', () => {
  const analysis = {
    fileBytes: 1000, macroEnabled: false, totalUncompressedBytes: 1000, hasCalcChain: true, hasThumbnail: false, rangesAtRisk: [],
    sheets: [sheet('Data', 'xl/worksheets/sheet1.xml', { declaredRows: 1_048_576, trailingEmptyRows: 1_048_000 }), sheet('Small', 'xl/worksheets/sheet2.xml')],
    largestParts: [
      { name: 'xl/worksheets/sheet1.xml', uncompressedBytes: 900, compressedBytes: 100 },
      { name: 'xl/sharedStrings.xml', uncompressedBytes: 50, compressedBytes: 20 },
      { name: 'xl/pivotCache/pivotCacheRecords1.xml', uncompressedBytes: 40, compressedBytes: 10 },
      { name: 'xl/worksheets/sheet2.xml', uncompressedBytes: 6, compressedBytes: 5 },
      { name: 'docProps/app.xml', uncompressedBytes: 4, compressedBytes: 4 },
    ],
  } as WorkbookAnalysis;

  it('flags sheets with far more declared rows than data', () => {
    expect(isBloated(analysis.sheets[0]!)).toBe(true);
    expect(isBloated(analysis.sheets[1]!)).toBe(false);
    // Sparse: declares row 1,048,576 but stores only a few empty rows below the data.
    expect(isBloated(sheet('Sparse', 'p', { declaredRows: 1_048_576, lastDataRow: 20, trailingEmptyRows: 257 }))).toBe(true);
  });

  it('names parts in plain words', () => {
    expect(describeParts(analysis).map((p) => p.label)).toEqual([
      'Data (sheet data)',
      'Shared text (all text cells)',
      'Pivot table cache',
      'Small (sheet data)',
      'docProps/app.xml',
    ]);
  });

  it('shows parts holding at least 1% (minimum 3) and sums up the rest', () => {
    const v = visibleParts(describeParts(analysis));
    expect(v.shown.map((p) => p.name)).toEqual(['xl/worksheets/sheet1.xml', 'xl/sharedStrings.xml', 'xl/pivotCache/pivotCacheRecords1.xml']);
    expect(v.hiddenCount).toBe(2);
    expect(v.hiddenShare).toBeCloseTo(0.01);
  });

  it('describes each working step', () => {
    expect(workingStep({ status: 'analyzing', stage: 'analysis' }).step).toContain('nothing is changed');
    expect(workingStep({ status: 'verifying', stage: 'debloat' }).step).toContain('every value and formula');
    expect(workingStep({ status: 'queued', stage: 'debloat' }).step).toContain('Waiting');
    expect(errorHelp('PASSWORD_PROTECTED')).toContain('Encrypt with Password');
    expect(errorHelp('INTEGRITY_FAILED')).toContain('original file is unchanged');
  });
});

describe('history and settings storage', () => {
  const entry = (jobId: string, over: Partial<HistoryEntry> = {}): HistoryEntry => ({
    jobId, fileName: `${jobId}.xlsx`, status: 'done', inputBytes: 100, outputBytes: 10, savedPercent: 90,
    errorMessage: null, finishedAt: '2026-12-03T10:00:00Z', expiresAt: '2026-12-03T10:30:00Z', ...over,
  });

  it('keeps the newest entry first and replaces entries by job id', () => {
    const store = new LocalHistoryStore(memoryStorage());
    store.upsert(entry('a'));
    store.upsert(entry('b'));
    store.upsert(entry('a', { savedPercent: 50 }));
    expect(store.list().map((e) => [e.jobId, e.savedPercent])).toEqual([['a', 50], ['b', 90]]);
  });

  it('marks an entry unavailable without moving it', () => {
    const store = new LocalHistoryStore(memoryStorage());
    store.upsert(entry('a'));
    store.upsert(entry('b'));
    store.markUnavailable('a');
    expect(store.list().map((e) => [e.jobId, e.expiresAt])).toEqual([['b', '2026-12-03T10:30:00Z'], ['a', '1970-01-01T00:00:00.000Z']]);
  });

  it(`keeps at most ${MAX_HISTORY} entries and clears`, () => {
    const store = new LocalHistoryStore(memoryStorage());
    for (let i = 0; i < MAX_HISTORY + 5; i++) store.upsert(entry(`j${i}`));
    expect(store.list()).toHaveLength(MAX_HISTORY);
    expect(store.list()[0]?.jobId).toBe(`j${MAX_HISTORY + 4}`);
    store.clear();
    expect(store.list()).toEqual([]);
  });

  it('survives corrupted or foreign data in storage', () => {
    const storage = memoryStorage();
    storage.setItem('excel-debloater:history:v1', '{not json');
    expect(new LocalHistoryStore(storage).list()).toEqual([]);
    storage.setItem('excel-debloater:history:v1', JSON.stringify([entry('ok'), { jobId: 1 }, null, 'x']));
    expect(new LocalHistoryStore(storage).list().map((e) => e.jobId)).toEqual(['ok']);
  });

  it('carries on when storage is full', () => {
    const full = { ...memoryStorage(), setItem: () => { throw new Error('QuotaExceededError'); } };
    expect(() => new LocalHistoryStore(full).upsert(entry('a'))).not.toThrow();
  });

  it('stores only known boolean rule choices', () => {
    const storage = memoryStorage();
    const settings = new LocalSettingsStore(storage, ['CALC_CHAIN', 'METADATA']);
    expect(settings.loadRules()).toBeNull();
    storage.setItem('excel-debloater:rules:v1', JSON.stringify({ CALC_CHAIN: false, METADATA: 'yes', EVIL: true }));
    expect(settings.loadRules()).toEqual({ CALC_CHAIN: false });
    settings.clearRules();
    expect(settings.loadRules()).toBeNull();
  });

  it('records finished jobs only, never file contents', () => {
    const base = { id: 'x', fileName: 'f.xlsx', inputBytes: 100, stage: 'debloat', progress: 100, rules: null,
      createdAt: 't0', updatedAt: 't1', expiresAt: 't2' } as const;
    expect(historyEntryFor({ ...base, status: 'processing' } as JobStatusView)).toBeNull();
    const failed = historyEntryFor({ ...base, status: 'failed', error: { code: 'CORRUPT_FILE', message: 'bad' } } as JobStatusView);
    expect(failed).toMatchObject({ status: 'failed', errorMessage: 'bad', outputBytes: null, finishedAt: 't1' });
    expect(Object.keys(failed ?? {}).sort()).toEqual(
      ['errorMessage', 'expiresAt', 'fileName', 'finishedAt', 'inputBytes', 'jobId', 'outputBytes', 'savedPercent', 'status'],
    );
  });
});

describe('wording', () => {
  it('says files stay on the computer in the desktop app, and go to a server on the web', async () => {
    const { DESKTOP_WORDING, WEB_WORDING, useWording, wording } = await import('../../src/web/wording.js');
    expect(DESKTOP_WORDING.storageAssurance(30)).toContain('stay on this computer');
    expect(WEB_WORDING.storageAssurance(30)).toContain('deleted from the server 30 minutes');
    expect(DESKTOP_WORDING.downloadLabel('43.8 KB')).toBe('Save copy (43.8 KB)');
    useWording(true);
    expect(wording()).toBe(DESKTOP_WORDING);
    useWording(false);
    expect(wording()).toBe(WEB_WORDING);
  });
});
