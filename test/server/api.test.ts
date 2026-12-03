import { existsSync, readdirSync } from 'node:fs';
import { join } from 'node:path';
import request from 'supertest';
import { afterEach, beforeEach, describe, expect, it } from 'vitest';
import { buildFixture } from '../fixtures.js';
import { valuedCells } from '../helpers/extract.js';
import { binaryParser, createHarness, upload, waitForStatus, type Harness } from './harness.js';

function encryptedWorkbook(): Uint8Array {
  const buf = Buffer.alloc(8192);
  Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]).copy(buf, 0);
  Buffer.from('EncryptionInfo', 'utf16le').copy(buf, 1024);
  Buffer.from('EncryptedPackage', 'utf16le').copy(buf, 1200);
  return buf;
}

describe('REST API (real child-process worker)', () => {
  let h: Harness;
  beforeEach(async () => {
    h = await createHarness();
  });
  afterEach(async () => {
    await h.cleanup();
  });

  it('serves health and rule metadata', async () => {
    expect((await request(h.app).get('/health')).body).toEqual({ status: 'ok' });
    const rules = await request(h.app).get('/api/rules');
    expect(rules.status).toBe(200);
    expect(rules.body.data.map((r: { id: string }) => r.id)).toContain('TRAILING_EMPTY_ROWS');
  });

  it('serves the limits the UI shows', async () => {
    const res = await request(h.app).get('/api/config');
    expect(res.body).toEqual({ maxUploadBytes: 50 * 1024 * 1024, jobTtlMinutes: 30, desktop: false });
  });

  it('serves the web UI with a CSP that works on plain-http localhost', async () => {
    const page = await request(h.app).get('/');
    expect(page.status).toBe(200);
    expect(page.headers['content-type']).toContain('text/html');
    expect(page.text).toContain('<script type="module" src="/js/web/main.js"></script>');
    expect(page.headers['content-security-policy']).toContain("script-src 'self'");
    expect(page.headers['content-security-policy']).not.toContain('upgrade-insecure-requests');
    expect(page.headers['strict-transport-security']).toBeUndefined();
    const script = await request(h.app).get('/js/web/main.js');
    expect(script.status).toBe(200);
    expect(script.headers['content-type']).toContain('javascript');
    expect((await request(h.app).get('/styles.css')).status).toBe(200);
  });

  it('runs upload -> analysis -> debloat -> verified download -> delete', async () => {
    const original = buildFixture('trailingRowsToMax');
    const created = await upload(h.app, 'Quarterly Report.xlsx', original);
    expect(created.status).toBe(202);
    const id: string = created.body.jobId;
    expect(created.headers.location).toBe(`/api/jobs/${id}`);

    const analyzed = await waitForStatus(h.app, id, ['analyzed', 'failed']);
    expect(analyzed.body).toMatchObject({ status: 'analyzed', progress: 100, fileName: 'Quarterly Report.xlsx', stage: 'analysis' });
    expect(analyzed.body.expiresAt).toEqual(expect.any(String));

    const analysis = await request(h.app).get(`/api/jobs/${id}/analysis`);
    expect(analysis.status).toBe(200);
    expect(analysis.body.sheets[0]).toMatchObject({ name: 'Data', declaredRows: 1_048_576, lastDataRow: 20 });
    expect(analysis.body.largestParts[0].name).toBe('xl/worksheets/sheet1.xml');

    // Nothing to download before the debloat ran.
    expect((await request(h.app).get(`/api/jobs/${id}/download`)).status).toBe(409);

    const started = await request(h.app).post(`/api/jobs/${id}/debloat`).send({ rules: { CALC_CHAIN: false } });
    expect(started.status).toBe(202);
    const done = await waitForStatus(h.app, id, ['done', 'failed']);
    expect(done.body.status).toBe('done');
    expect(done.body.rules).toMatchObject({ CALC_CHAIN: false, TRAILING_EMPTY_ROWS: true, METADATA: false });
    expect(done.body.result.verification.passed).toBe(true);
    expect(done.body.result.outputBytes).toBeLessThan(done.body.result.inputBytes);
    expect(done.body.result.analysis).toBeUndefined();

    const download = await request(h.app).get(`/api/jobs/${id}/download`).buffer(true).parse(binaryParser);
    expect(download.status).toBe(200);
    expect(download.headers['content-type']).toContain('spreadsheetml.sheet');
    expect(download.headers['content-disposition']).toBe('attachment; filename="Quarterly Report_debloated.xlsx"');
    expect(download.headers['cache-control']).toBe('no-store');
    const output = new Uint8Array(download.body as Buffer);
    expect(output.length).toBe(done.body.result.outputBytes);
    expect(valuedCells(output)).toEqual(valuedCells(original));

    expect((await request(h.app).delete(`/api/jobs/${id}`)).status).toBe(204);
    expect((await request(h.app).get(`/api/jobs/${id}`)).status).toBe(404);
    expect(existsSync(join(h.dataDir, id))).toBe(false);
  });

  it('keeps .xlsm as .xlsm with the macro content type', async () => {
    const id = (await upload(h.app, 'macros.xlsm', buildFixture('macroWorkbook'))).body.jobId as string;
    await waitForStatus(h.app, id, ['analyzed']);
    await request(h.app).post(`/api/jobs/${id}/debloat`).send({});
    await waitForStatus(h.app, id, ['done']);
    const download = await request(h.app).get(`/api/jobs/${id}/download`).buffer(true).parse(binaryParser);
    expect(download.headers['content-type']).toContain('application/vnd.ms-excel.sheet.macroEnabled.12');
    expect(download.headers['content-disposition']).toContain('macros_debloated.xlsm');
  });

  it('can re-run the debloat with different rules', async () => {
    const id = (await upload(h.app, 'a.xlsx', buildFixture('staleCalcChain'))).body.jobId as string;
    await waitForStatus(h.app, id, ['analyzed']);
    await request(h.app).post(`/api/jobs/${id}/debloat`).send({ rules: { CALC_CHAIN: false } });
    expect((await waitForStatus(h.app, id, ['done'])).body.result.calcChainRemoved).toBe(false);
    await request(h.app).post(`/api/jobs/${id}/debloat`).send({ rules: { CALC_CHAIN: true } });
    expect((await waitForStatus(h.app, id, ['done'])).body.result.calcChainRemoved).toBe(true);
  });

  it.each([
    ['legacy.xls', buildFixture('nothingToRemove'), 415, 'UNSUPPORTED_FORMAT'],
    ['notes.txt', new Uint8Array([1, 2, 3]), 415, 'UNSUPPORTED_FORMAT'],
    ['corrupt.xlsx', new Uint8Array(Array.from({ length: 4096 }, (_, i) => (i * 7) % 251)), 422, 'CORRUPT_FILE'],
    ['protected.xlsx', encryptedWorkbook(), 422, 'PASSWORD_PROTECTED'],
  ])('rejects %s with %i %s and keeps no files', async (name, data, status, code) => {
    const res = await upload(h.app, name, data);
    expect(res.status).toBe(status);
    expect(res.body.error.code).toBe(code);
    expect(res.body.error.message).toEqual(expect.any(String));
    expect(readdirSync(h.dataDir)).toEqual([]);
  });

  it('marks the job failed when the zip is damaged inside', async () => {
    const data = buildFixture('nothingToRemove').slice(0, 200); // valid signature, truncated archive
    const id = (await upload(h.app, 'truncated.xlsx', data)).body.jobId as string;
    const failed = await waitForStatus(h.app, id, ['failed', 'analyzed']);
    expect(failed.body.status).toBe('failed');
    expect(failed.body.error.code).toBe('CORRUPT_FILE');
    expect((await request(h.app).get(`/api/jobs/${id}/analysis`)).status).toBe(409);
    expect((await request(h.app).post(`/api/jobs/${id}/debloat`).send({})).body.error.code).toBe('JOB_NOT_READY');
  });

  it('rejects requests without a file', async () => {
    const res = await request(h.app).post('/api/jobs').field('other', 'x');
    expect(res.status).toBe(400);
    expect(res.body.error.code).toBe('NO_FILE');
    const notMultipart = await request(h.app).post('/api/jobs').send({ file: 'x' });
    expect(notMultipart.status).toBe(415);
  });

  it('validates the debloat body', async () => {
    const id = (await upload(h.app, 'a.xlsx', buildFixture('nothingToRemove'))).body.jobId as string;
    await waitForStatus(h.app, id, ['analyzed']);
    const unknownRule = await request(h.app).post(`/api/jobs/${id}/debloat`).send({ rules: { NOPE: true } });
    expect(unknownRule.status).toBe(400);
    expect(unknownRule.body.error.code).toBe('VALIDATION_ERROR');
    const notBoolean = await request(h.app).post(`/api/jobs/${id}/debloat`).send({ rules: { METADATA: 'yes' } });
    expect(notBoolean.status).toBe(400);
    const badJson = await request(h.app).post(`/api/jobs/${id}/debloat`).set('Content-Type', 'application/json').send('{oops');
    expect(badJson.status).toBe(400);
    expect(badJson.body.error.code).toBe('INVALID_JSON');
  });

  it('answers 404 for unknown and malformed job ids and unknown routes', async () => {
    expect((await request(h.app).get('/api/jobs/9b1deb4d-3b7d-4bad-9bdd-2b0d7b3dcb6d')).body.error.code).toBe('JOB_NOT_FOUND');
    expect((await request(h.app).get('/api/jobs/..%2F..%2Fetc')).status).toBe(404);
    expect((await request(h.app).delete('/api/jobs/not-a-uuid')).status).toBe(404);
    expect((await request(h.app).get('/api/nothing')).body.error.code).toBe('NOT_FOUND');
  });

  it('sets security headers and no CORS headers', async () => {
    const res = await request(h.app).get('/health').set('Origin', 'https://evil.example');
    expect(res.headers['x-content-type-options']).toBe('nosniff');
    expect(res.headers['content-security-policy']).toBeDefined();
    expect(res.headers['access-control-allow-origin']).toBeUndefined();
    expect(res.headers['x-powered-by']).toBeUndefined();
  });
});

describe('upload limits', () => {
  it('rejects a file over the limit with 413 and keeps no files', async () => {
    const h = await createHarness({ maxUploadBytes: 1024 });
    try {
      const big = buildFixture('trailingRowsToMax');
      expect(big.length).toBeGreaterThan(1024);
      const res = await upload(h.app, 'big.xlsx', big);
      expect(res.status).toBe(413);
      expect(res.body.error.code).toBe('FILE_TOO_LARGE');
      expect(readdirSync(h.dataDir)).toEqual([]);
    } finally {
      await h.cleanup();
    }
  });

  it('answers 503 when the job limit is reached', async () => {
    const h = await createHarness({ maxJobs: 1 });
    try {
      expect((await upload(h.app, 'a.xlsx', buildFixture('nothingToRemove'))).status).toBe(202);
      const second = await upload(h.app, 'b.xlsx', buildFixture('nothingToRemove'));
      expect(second.status).toBe(503);
      expect(second.body.error.code).toBe('SERVER_BUSY');
    } finally {
      await h.cleanup();
    }
  });
});
