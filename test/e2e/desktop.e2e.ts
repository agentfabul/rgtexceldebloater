import { existsSync, mkdtempSync, readFileSync, readdirSync, rmSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join, resolve } from 'node:path';
import { _electron as electron, type ElectronApplication, type Page } from 'playwright-core';
import { afterAll, describe, expect, it } from 'vitest';
import { buildFixture } from '../fixtures.js';
import { valuedCells } from '../helpers/extract.js';

/**
 * The desktop app, end to end. By default it runs the development build (`electron .`);
 * set E2E_DESKTOP_EXE to the packaged "Excel Debloater.exe" (release/win-unpacked) to test
 * the installed form, including the asar archive and the forked worker.
 */
const EXE = process.env.E2E_DESKTOP_EXE;

describe('desktop app', () => {
  const userData = mkdtempSync(join(tmpdir(), 'debloat-desktop-user-'));
  const downloads = mkdtempSync(join(tmpdir(), 'debloat-desktop-dl-'));
  let app: ElectronApplication | undefined;

  afterAll(async () => {
    await app?.close().catch(() => undefined);
    rmSync(userData, { recursive: true, force: true });
    rmSync(downloads, { recursive: true, force: true });
  });

  async function launch(): Promise<Page> {
    app = await electron.launch({
      ...(EXE ? { executablePath: resolve(EXE), args: [] } : { args: ['.'] }),
      env: { ...process.env, DEBLOATER_USER_DATA_DIR: userData, DEBLOATER_E2E_DOWNLOAD_DIR: downloads },
    });
    const page = await app.firstWindow();
    await page.locator('#view-upload').waitFor({ state: 'visible' });
    return page;
  }

  const text = (page: Page, sel: string) => expect.poll(() => page.locator(sel).first().innerText(), { timeout: 15_000 });

  it('debloats a workbook locally, saves the copy, and keeps the server private to the window', async () => {
    const page = await launch();
    expect(await page.title()).toBe('Excel Debloater');
    await text(page, '#storage-assurance').toContain('stay on this computer');

    const original = buildFixture('trailingRowsToMax');
    await page.setInputFiles('#file-input', { name: 'Local Report.xlsx', mimeType: 'application/octet-stream', buffer: Buffer.from(original) });
    await page.locator('#view-analysis').waitFor({ state: 'visible', timeout: 60_000 });
    await page.click('#debloat-btn');
    await page.locator('#view-result').waitFor({ state: 'visible', timeout: 60_000 });
    await text(page, '#verified-badge').toContain('Verified: all values and formulas identical');
    await text(page, '#download-link').toContain('Save copy');

    await page.click('#download-link');
    const saved = join(downloads, 'Local Report_debloated.xlsx');
    await expect.poll(() => existsSync(saved), { timeout: 15_000 }).toBe(true);
    await expect.poll(() => readFileSync(saved).length > 0).toBe(true);
    const output = new Uint8Array(readFileSync(saved));
    expect(valuedCells(output)).toEqual(valuedCells(original));

    // The local server refuses anyone but the app window.
    const url = new URL(page.url());
    expect(url.hostname).toBe('127.0.0.1');
    expect(url.search).toBe(''); // the launch secret is not left in the address
    expect((await fetch(`${url.origin}/api/config`)).status).toBe(403);
    expect((await fetch(`${url.origin}/?token=guess`)).status).toBe(403);

    // Quitting deletes the job's temp files.
    const jobId = /#\/jobs\/([0-9a-f-]{36})/.exec(page.url())?.[1];
    expect(jobId).toBeDefined();
    const dataDir = await app!.evaluate(({ app: a }) => a.getPath('temp'));
    await app!.close();
    app = undefined;
    const jobsDir = join(dataDir, 'excel-debloater-desktop');
    expect(existsSync(join(jobsDir, jobId!))).toBe(false);
    expect(existsSync(jobsDir) ? readdirSync(jobsDir).filter((n) => n === jobId) : []).toEqual([]);
  });

  it('keeps the history across restarts (same port, same localStorage)', async () => {
    const page = await launch();
    await expect.poll(() => page.locator('#history-list li').count(), { timeout: 10_000 }).toBe(1);
    await text(page, '#history-list li').toContain('Local Report.xlsx');
    await text(page, '#history-list li').toContain('No longer available'); // temp copy deleted on quit
  });
});
