import { afterEach, describe, expect, it } from 'vitest';
import { ChildProcessExecutor } from '../../src/server/jobs/executor.js';
import { buildFixture } from '../fixtures.js';
import { tempDir, type TempDir } from '../helpers/xlsx.js';
import { realExecutor } from './harness.js';

describe('ChildProcessExecutor', () => {
  let dir: TempDir;
  afterEach(() => dir?.cleanup());

  it('runs an analysis in a child process and reports progress', async () => {
    dir = tempDir();
    const input = dir.file('in.xlsx', buildFixture('trailingRowsToMax'));
    const progress: number[] = [];
    const outcome = await realExecutor().start({ kind: 'analyze', inputPath: input }, (e) => progress.push(e.overall)).outcome;
    expect(outcome.kind).toBe('analysis');
    expect(progress.at(-1)).toBe(1);
  });

  it('reports engine errors with their code', async () => {
    dir = tempDir();
    const input = dir.file('in.xlsx', new Uint8Array([0x50, 0x4b, 0x03, 0x04, 0, 0, 0]));
    const outcome = await realExecutor().start({ kind: 'analyze', inputPath: input }, () => {}).outcome;
    expect(outcome).toMatchObject({ kind: 'error', error: { code: 'CORRUPT_FILE' } });
  });

  it('stops a task that exceeds the timeout', async () => {
    dir = tempDir();
    const input = dir.file('in.xlsx', buildFixture('trailingRowsToMax'));
    const outcome = await realExecutor({ timeoutMs: 1 }).start({ kind: 'analyze', inputPath: input }, () => {}).outcome;
    expect(outcome).toMatchObject({ kind: 'error', error: { code: 'TIMEOUT' } });
  });

  it('cancel() waits for the process to exit', async () => {
    dir = tempDir();
    const input = dir.file('in.xlsx', buildFixture('trailingRowsToMax'));
    const handle = realExecutor().start({ kind: 'analyze', inputPath: input }, () => {});
    await handle.cancel();
    await expect(handle.outcome).resolves.toMatchObject({ kind: 'error', error: { code: 'CANCELLED' } });
  });

  it('reports a crashed worker instead of hanging', async () => {
    const executor = new ChildProcessExecutor({ workerScript: 'does-not-exist.js', timeoutMs: 30_000, maxMemoryMb: 256 });
    const outcome = await executor.start({ kind: 'analyze', inputPath: 'x.xlsx' }, () => {}).outcome;
    expect(outcome).toMatchObject({ kind: 'error', error: { code: 'WORKER_CRASHED' } });
  });
});
