import { existsSync, mkdirSync, writeFileSync } from 'node:fs';
import { join } from 'node:path';
import { Readable } from 'node:stream';
import { afterEach, describe, expect, it } from 'vitest';
import { DEFAULT_RULES, type DebloatResult, type WorkbookAnalysis } from '../../src/engine/index.js';
import { sanitizeFileName, debloatedFileName } from '../../src/server/jobs/naming.js';
import { buildFixture } from '../fixtures.js';
import { createHarness, eventually, FakeExecutor, type Harness } from './harness.js';

const analysis = { sheets: [] } as unknown as WorkbookAnalysis;
const result = (passed = true) =>
  ({ analysis, inputBytes: 10, outputBytes: 5, verification: { passed, failures: [] } }) as unknown as DebloatResult;

describe('JobService (controlled executor)', () => {
  let h: Harness;
  let fake: FakeExecutor;
  let clock: number;

  async function setup(concurrency = 2) {
    fake = new FakeExecutor();
    clock = Date.parse('2026-12-03T10:00:00Z');
    h = await createHarness({ executor: fake, concurrency, ttlMs: 30 * 60_000, now: () => new Date(clock) });
  }
  afterEach(async () => {
    await h.cleanup();
  });

  const newJob = () => h.service.createFromUpload('book.xlsx', Readable.from([Buffer.from(buildFixture('nothingToRemove'))]));
  const status = async (id: string) => (await h.repo.get(id))?.status;

  async function analyzed(): Promise<string> {
    const job = await newJob();
    await eventually(() => fake.started.length > 0 && fake.last.task.kind === 'analyze');
    fake.last.finish({ kind: 'analysis', analysis });
    await eventually(async () => (await status(job.id)) === 'analyzed');
    return job.id;
  }

  it('maps engine progress to status and percent', async () => {
    await setup();
    const id = await analyzed();
    await h.service.startDebloat(id, { METADATA: true });
    await eventually(() => fake.last.task.kind === 'debloat');
    expect(fake.last.task).toMatchObject({ kind: 'debloat', rules: { ...DEFAULT_RULES, METADATA: true } });
    fake.last.progress({ phase: 'analyzing', phaseFraction: 0.5, overall: 0.2 });
    await eventually(async () => (await h.repo.get(id))?.progress === 20);
    expect(await status(id)).toBe('processing');
    fake.last.progress({ phase: 'verifying', phaseFraction: 0.5, overall: 0.9 });
    await eventually(async () => (await status(id)) === 'verifying');
    fake.last.finish({ kind: 'result', result: result() });
    await eventually(async () => (await status(id)) === 'done');
    const job = await h.repo.get(id);
    expect(job?.progress).toBe(100);
    expect(job?.expiresAt).toBe('2026-12-03T10:30:00.000Z');
  });

  it('refuses a second debloat while one is running', async () => {
    await setup();
    const id = await analyzed();
    await h.service.startDebloat(id, {});
    await expect(h.service.startDebloat(id, {})).rejects.toMatchObject({ status: 409, code: 'JOB_BUSY' });
  });

  it('withholds the download when verification failed', async () => {
    await setup();
    const id = await analyzed();
    await h.service.startDebloat(id, {});
    await eventually(() => fake.last.task.kind === 'debloat');
    // A stray output file must never be served.
    const out = join(h.dataDir, id, 'output.xlsx');
    writeFileSync(out, 'partial');
    fake.last.finish({ kind: 'error', error: { code: 'INTEGRITY_FAILED', message: 'Integrity verification failed: cell A1 differs' } });
    await eventually(async () => (await status(id)) === 'failed');
    expect((await h.repo.get(id))?.error?.code).toBe('INTEGRITY_FAILED');
    expect(existsSync(out)).toBe(false);
    await expect(h.service.openDownload(id)).rejects.toMatchObject({ status: 409, code: 'JOB_NOT_READY' });
  });

  it('never serves a "done" job whose result did not pass verification', async () => {
    await setup();
    const id = await analyzed();
    await h.service.startDebloat(id, {});
    await eventually(() => fake.last.task.kind === 'debloat');
    fake.last.finish({ kind: 'result', result: result(false) });
    await eventually(async () => (await status(id)) === 'done');
    await expect(h.service.openDownload(id)).rejects.toMatchObject({ code: 'JOB_NOT_READY' });
  });

  it('runs at most `concurrency` tasks and queues the rest in order', async () => {
    await setup(1);
    const a = await newJob();
    const b = await newJob();
    await eventually(() => fake.started.length === 1);
    expect(await status(b.id)).toBe('queued');
    fake.last.finish({ kind: 'analysis', analysis });
    await eventually(() => fake.started.length === 2);
    expect(await status(a.id)).toBe('analyzed');
    expect(fake.last.task).toMatchObject({ inputPath: expect.stringContaining(b.id) });
  });

  it('deleting a running job cancels it and removes its files', async () => {
    await setup();
    const job = await newJob();
    await eventually(() => fake.started.length === 1);
    await h.service.delete(job.id);
    expect(fake.last.cancelled).toBe(true);
    expect(await h.repo.get(job.id)).toBeUndefined();
    expect(existsSync(join(h.dataDir, job.id))).toBe(false);
  });

  it('deletes jobs and files 30 minutes after they finish, not before', async () => {
    await setup();
    const id = await analyzed();
    clock += 29 * 60_000;
    expect(await h.service.sweepExpired()).toBe(0);
    expect(existsSync(join(h.dataDir, id))).toBe(true);
    clock += 2 * 60_000;
    expect(await h.service.sweepExpired()).toBe(1);
    expect(await h.repo.get(id)).toBeUndefined();
    expect(existsSync(join(h.dataDir, id))).toBe(false);
  });

  it('never expires a job while it is running', async () => {
    await setup();
    const id = await analyzed();
    await h.service.startDebloat(id, {});
    clock += 120 * 60_000;
    expect(await h.service.sweepExpired()).toBe(0);
    expect(await status(id)).not.toBeUndefined();
  });

  it('removes leftover job folders on startup but nothing else', async () => {
    await setup();
    const orphan = join(h.dataDir, '0f8fad5b-d9cb-469f-a165-70867728950e');
    const unrelated = join(h.dataDir, 'keep-me');
    mkdirSync(orphan);
    mkdirSync(unrelated);
    await h.service.init();
    expect(existsSync(orphan)).toBe(false);
    expect(existsSync(unrelated)).toBe(true);
  });
});

describe('file names', () => {
  it('strips folders, reserved and control characters', () => {
    expect(sanitizeFileName('C:\\Users\\x\\..\\Report.xlsx')).toBe('Report.xlsx');
    expect(sanitizeFileName('../../etc/passwd.xlsx')).toBe('passwd.xlsx');
    expect(sanitizeFileName('a<b>c:"d|e?f*\u0007.xlsm')).toBe('abcdef.xlsm');
    expect(sanitizeFileName(`${'x'.repeat(400)}.xlsx`)).toHaveLength(155);
  });

  it('builds the download name and keeps the extension', () => {
    expect(debloatedFileName('Sales 2026.xlsx', '.xlsx')).toBe('Sales 2026_debloated.xlsx');
    expect(debloatedFileName('macros.XLSM', '.xlsm')).toBe('macros_debloated.xlsm');
  });
});
