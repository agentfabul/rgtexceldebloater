import type { AddressInfo } from 'node:net';
import type { Server } from 'node:http';
import { chromium, type Browser, type Page } from 'playwright-core';
import { afterAll, beforeAll, beforeEach, describe, expect, it } from 'vitest';
import { buildFixture } from '../fixtures.js';
import { valuedCells } from '../helpers/extract.js';
import { createHarness, type Harness } from '../server/harness.js';

/**
 * End-to-end: the real server, the real worker process and the installed Microsoft Edge.
 * Set E2E_BROWSER_CHANNEL=chrome to use Google Chrome instead.
 */
const CHANNEL = process.env.E2E_BROWSER_CHANNEL ?? 'msedge';

describe('web UI', () => {
  let h: Harness;
  let server: Server;
  let base: string;
  let browser: Browser;
  let page: Page;
  const consoleErrors: string[] = [];

  beforeAll(async () => {
    h = await createHarness();
    server = h.app.listen(0, '127.0.0.1');
    await new Promise<void>((r) => server.once('listening', () => r()));
    base = `http://127.0.0.1:${(server.address() as AddressInfo).port}`;
    browser = await chromium.launch({ channel: CHANNEL, headless: true });
  });

  afterAll(async () => {
    await browser?.close();
    server?.close();
    await h?.cleanup();
  });

  beforeEach(async () => {
    // One browser context per test: fresh localStorage unless a test reuses `page`.
    const context = await browser.newContext({ acceptDownloads: true });
    page = await context.newPage();
    page.on('console', (m) => {
      if (m.type() === 'error') consoleErrors.push(m.text());
    });
    page.on('pageerror', (e) => consoleErrors.push(e.message));
    await page.goto(base);
  });

  // Retrying checks (Playwright's own matchers belong to its test runner, not Vitest).
  const textOf = (sel: string) => expect.poll(() => page.locator(sel).first().innerText(), { timeout: 10_000 });
  const isVisible = (sel: string) => expect.poll(() => page.locator(sel).isVisible(), { timeout: 10_000 });
  const isChecked = (sel: string) => expect.poll(() => page.locator(sel).isChecked(), { timeout: 10_000 });
  const count = (sel: string) => expect.poll(() => page.locator(sel).count(), { timeout: 10_000 });
  const isFocused = (sel: string) =>
    expect.poll(() => page.locator(sel).evaluate((el) => el === el.ownerDocument.activeElement), { timeout: 10_000 });

  const upload = (name: string, data: Uint8Array) =>
    page.setInputFiles('#file-input', { name, mimeType: 'application/octet-stream', buffer: Buffer.from(data) });

  it('runs the whole flow: upload, analysis, rules, verified result, download, history', async () => {
    const original = buildFixture('trailingRowsToMax');
    await textOf('#upload-hint').toBe('.xlsx or .xlsm, up to 50 MB');
    await upload('Quarterly Report.xlsx', original);

    // Analysis screen: why the file is big, before anything changes.
    await page.locator('#view-analysis').waitFor({ state: 'visible' });
    await isFocused('#analysis-title').toBe(true);
    await textOf('#sheets-table tbody tr:has(th:text-is("Data"))').toContain('1,048,576');
    await textOf('#sheets-table tbody tr:has(th:text-is("Data"))').toContain('bloated');
    await textOf('#parts-list li').toContain('Data (sheet data)');
    expect(page.url()).toMatch(/#\/jobs\/[0-9a-f-]{36}$/);

    // Rule toggles: defaults from the API; switch one off.
    await isChecked('#rule-METADATA').toBe(false);
    await isChecked('#rule-CALC_CHAIN').toBe(true);
    await page.locator('label[for="rule-CALC_CHAIN"]').click();
    await page.click('#debloat-btn');

    // Result screen.
    await page.locator('#view-result').waitFor({ state: 'visible', timeout: 60_000 });
    await isVisible('#verified-badge').toBe(true);
    await textOf('#verified-badge').toContain('Verified: all values and formulas identical');
    await textOf('#result-title').toContain('smaller');
    await textOf('#result-table tbody').toContain('Data');
    await textOf('#result-extras').not.toContain('Calculation chain');

    // Download: the verified copy, named after the original, with identical valued cells.
    const [download] = await Promise.all([page.waitForEvent('download'), page.click('#download-link')]);
    expect(download.suggestedFilename()).toBe('Quarterly Report_debloated.xlsx');
    const path = await download.path();
    const { readFileSync } = await import('node:fs');
    const output = new Uint8Array(readFileSync(path));
    expect(output.length).toBeLessThan(original.length);
    expect(valuedCells(output)).toEqual(valuedCells(original));

    // History (localStorage) shows the job, survives a reload, and remembers the rule choice.
    await count('#history-list li').toBe(1);
    await textOf('#history-list li').toContain('Quarterly Report.xlsx');
    await page.reload();
    await page.locator('#view-result').waitFor({ state: 'visible' }); // resumed from the URL
    await count('#history-list li').toBe(1);
    const stored = (await page.evaluate('Object.keys(localStorage)')) as string[];
    expect(stored.sort()).toEqual(['excel-debloater:history:v1', 'excel-debloater:rules:v1']);
    const historyJson = (await page.evaluate("localStorage.getItem('excel-debloater:history:v1')")) as string;
    expect(historyJson).toContain('Quarterly Report.xlsx');
    expect(historyJson).not.toContain('<sheetData');

    await page.click('#result-new');
    await page.locator('#view-upload').waitFor({ state: 'visible' });
    expect(new URL(page.url()).hash).toBe('');
    await upload('second.xlsx', buildFixture('nothingToRemove'));
    await page.locator('#view-analysis').waitFor({ state: 'visible' });
    await isChecked('#rule-CALC_CHAIN').toBe(false); // saved setting
    await page.click('#rules-reset');
    await isChecked('#rule-CALC_CHAIN').toBe(true);

    // Clear history asks first.
    await page.click('#analysis-start-over');
    page.once('dialog', (d) => void d.accept());
    await page.click('#history-clear');
    await count('#history-list li').toBe(0);
    await isVisible('#history-empty').toBe(true);
    expect(consoleErrors).toEqual([]);
  });

  it('rejects a legacy .xls in the browser without uploading', async () => {
    const before = await h.repo.count();
    await upload('old.xls', new Uint8Array([1, 2, 3]));
    await isVisible('#upload-error').toBe(true);
    await textOf('#upload-error').toContain('save it as .xlsx');
    expect(await h.repo.count()).toBe(before);
  });

  it('shows the server error for a corrupt workbook with a recovery hint', async () => {
    await upload('broken.xlsx', new Uint8Array(4096).fill(7));
    await textOf('#upload-error').toContain('not a valid .xlsx/.xlsm workbook');
    await textOf('#upload-error').toContain('Save As');
  });

  it('shows a clear message for an unknown or expired job link', async () => {
    await page.goto(`${base}/#/jobs/9b1deb4d-3b7d-4bad-9bdd-2b0d7b3dcb6d`);
    await page.locator('#view-error').waitFor({ state: 'visible' });
    await textOf('#error-title').toBe('This file is no longer available');
    await page.click('#error-retry');
    await page.locator('#view-upload').waitFor({ state: 'visible' });
  });

  it('works with the keyboard: the file input is reachable and focus is visible', async () => {
    await page.keyboard.press('Tab'); // skip link
    await isFocused('.skip-link').toBe(true);
    await page.keyboard.press('Tab');
    await isFocused('#file-input').toBe(true);
    const outline = await page.locator('#dropzone').evaluate((el) => el.ownerDocument.defaultView?.getComputedStyle(el).outlineStyle);
    expect(outline).toBe('solid');
  });

  it('fits a phone screen without horizontal page scroll', async () => {
    await page.setViewportSize({ width: 360, height: 740 });
    await upload('phone.xlsx', buildFixture('trailingRowsToMax'));
    await page.locator('#view-analysis').waitFor({ state: 'visible' });
    const overflow = await page.locator('html').evaluate((el) => el.scrollWidth - el.clientWidth);
    expect(overflow).toBeLessThanOrEqual(0);
  });
});
