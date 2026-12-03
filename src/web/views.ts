/** Render functions: API data in, DOM out. No state, no network. */
import type { AnalysisView, JobStatusView, RangeAtRisk, RuleInfo, RuleOptions } from '../shared/apiTypes.js';
import { describeParts, isBloated, sheetChanged, summarizeAnalysis, visibleParts } from './describe.js';
import { byId, h, setChildren } from './dom.js';
import { formatBytes, formatCount, formatDateTime, formatPercent, formatTime, plural } from './format.js';
import type { HistoryEntry } from './storage.js';
import { wording } from './wording.js';

function stat(label: string, value: string, className?: string): HTMLElement {
  return h('div', { class: className }, h('dt', {}, label), h('dd', {}, value));
}

// ---- Analysis ----------------------------------------------------------------

export function renderAnalysis(job: JobStatusView, analysis: AnalysisView): void {
  byId('analysis-file').textContent = job.fileName;
  const summary = summarizeAnalysis(analysis);

  setChildren(
    byId('analysis-stats'),
    stat('File size', formatBytes(analysis.fileBytes)),
    stat('Unzipped size', formatBytes(analysis.totalUncompressedBytes)),
    stat('Sheets', formatCount(summary.sheetCount)),
    stat('Empty rows below data', formatCount(summary.trailingRows)),
    stat('Removable empty cells', formatCount(summary.removableCells)),
  );

  const verdict = byId('analysis-verdict');
  if (summary.bloatedSheets > 0) {
    verdict.textContent =
      `${plural(summary.bloatedSheets, 'sheet declares', 'sheets declare')} far more rows or cells than hold data. ` +
      'Removing that empty structure is what makes the file smaller; your data stays as it is.';
  } else {
    verdict.textContent = 'This file has little empty structure, so expect only a small saving.';
  }

  const tbody = byId('sheets-table').querySelector('tbody') as HTMLTableSectionElement;
  setChildren(
    tbody,
    ...analysis.sheets.map((s) =>
      h(
        'tr',
        {},
        h('th', { scope: 'row' }, s.name, isBloated(s) ? h('span', { class: 'tag' }, 'bloated') : null, s.state !== 'visible' ? h('span', { class: 'muted' }, ` (${s.state})`) : null),
        h('td', { class: 'num' }, formatCount(s.declaredRows)),
        h('td', { class: 'num' }, formatCount(s.rowsWithData)),
        h('td', { class: 'num' }, formatCount(s.trailingEmptyRows)),
        h('td', { class: 'num' }, formatCount(s.removableEmptyCells)),
        h('td', { class: 'num' }, formatBytes(s.xmlBytes)),
      ),
    ),
  );

  const bloatedParts = new Set(analysis.sheets.filter(isBloated).map((s) => s.part));
  const parts = visibleParts(describeParts(analysis));
  setChildren(
    byId('parts-list'),
    ...parts.shown.map((p) => {
      const fill = h('div', { class: bloatedParts.has(p.name) ? 'bar-fill is-bloat' : 'bar-fill' });
      fill.style.width = `${Math.max(0.5, p.share * 100).toFixed(2)}%`;
      return h(
        'li',
        {},
        h(
          'div',
          { class: 'bar-head' },
          h('span', { class: 'bar-label' }, p.label, p.label !== p.name ? h('code', {}, p.name) : null),
          h('span', { class: 'num' }, `${formatBytes(p.uncompressedBytes)} (${formatPercent(Math.round(p.share * 1000) / 10)})`),
        ),
        h('div', { class: 'bar-track', 'aria-hidden': 'true' }, fill),
      );
    }),
    parts.hiddenCount > 0
      ? h('li', { class: 'hint' }, `and ${plural(parts.hiddenCount, 'smaller part', 'smaller parts')} (${formatPercent(Math.round(parts.hiddenShare * 1000) / 10)} of the file together)`)
      : null,
  );

  renderRisks(byId('analysis-risks'), analysis.rangesAtRisk);
}

export function renderRules(rules: RuleInfo[], chosen: RuleOptions): void {
  setChildren(
    byId('rules-list'),
    ...rules.map((r) => {
      const id = `rule-${r.id}`;
      const descId = `${id}-desc`;
      return h(
        'label',
        { class: 'rule', for: id },
        h('input', { type: 'checkbox', id, name: r.id, checked: chosen[r.id], 'aria-describedby': descId }),
        h('span', { class: 'rule-title' }, r.title, r.defaultEnabled ? null : h('span', { class: 'rule-off-default' }, 'Off by default')),
        h('span', { class: 'rule-desc', id: descId }, r.description),
        r.warning ? h('span', { class: 'rule-warning' }, `Warning: ${r.warning}`) : null,
      );
    }),
  );
}

export function readRules(rules: RuleInfo[]): RuleOptions {
  const out = {} as RuleOptions;
  for (const r of rules) out[r.id] = (byId<HTMLInputElement>(`rule-${r.id}`)).checked;
  return out;
}

function renderRisks(container: HTMLElement, risks: RangeAtRisk[]): void {
  if (risks.length === 0) {
    setChildren(container);
    return;
  }
  setChildren(
    container,
    h(
      'div',
      { class: 'alert alert-warning' },
      h('p', { class: 'alert-title' }, 'Ranges that reach beyond the data (left unchanged)'),
      h('p', {}, 'These named ranges, print areas or filters point past the area that is kept. They are reported, never changed; check them in Excel if they matter to you.'),
      h('ul', {}, ...risks.map((r) => h('li', {}, `${r.name}: ${r.sheet}!${r.ref}. ${r.detail}`))),
    ),
  );
}

// ---- Result ------------------------------------------------------------------

export function renderResult(job: JobStatusView, downloadUrl: string): void {
  const r = job.result;
  if (!r) return;
  byId('result-file').textContent = job.fileName;
  byId('verified-badge').hidden = !r.verification.passed;
  byId('result-title').textContent =
    r.savedBytes > 0 ? `Your file is ${formatPercent(r.savedPercent)} smaller` : 'Nothing to remove: this file was already lean';

  setChildren(
    byId('result-kpis'),
    stat('Before', formatBytes(r.inputBytes)),
    stat('After', formatBytes(r.outputBytes)),
    stat('Saved', formatPercent(Math.max(0, r.savedPercent)), 'kpi-saved'),
  );

  const v = r.verification;
  byId('verified-detail').textContent =
    `Compared ${plural(v.valuedCellsCompared, 'cell with a value or formula', 'cells with values or formulas')} ` +
    `across ${plural(v.sheetsCompared, 'sheet', 'sheets')}; ${plural(v.partsByteIdentical, 'other part is', 'other parts are')} byte-for-byte identical.`;

  const link = byId<HTMLAnchorElement>('download-link');
  link.href = downloadUrl;
  link.textContent = wording().downloadLabel(formatBytes(r.outputBytes));

  byId('result-expiry').textContent = job.expiresAt ? wording().expiry(formatTime(job.expiresAt)) : '';

  const changed = r.sheets.filter(sheetChanged);
  const unchanged = r.sheets.length - changed.length;
  const tbody = byId('result-table').querySelector('tbody') as HTMLTableSectionElement;
  setChildren(
    tbody,
    ...changed.map((s) =>
      h(
        'tr',
        {},
        h('th', { scope: 'row' }, s.name),
        h('td', { class: 'num' }, formatCount(s.rowsRemoved)),
        h('td', { class: 'num' }, formatCount(s.cellsRemoved)),
        h('td', { class: 'num' }, formatCount(s.rangesTrimmed)),
        h('td', {}, s.dimensionBefore === s.dimensionAfter ? (s.dimensionAfter ?? '') : `${s.dimensionBefore ?? '?'} → ${s.dimensionAfter ?? '?'}`),
        h('td', { class: 'num' }, `${formatBytes(s.xmlBytesBefore)} → ${formatBytes(s.xmlBytesAfter)}`),
      ),
    ),
    changed.length === 0 ? h('tr', {}, h('td', { colspan: 6, class: 'muted' }, 'No sheet needed changes.')) : null,
  );

  const extras: string[] = [];
  if (unchanged > 0 && changed.length > 0) extras.push(`${plural(unchanged, 'other sheet was', 'other sheets were')} already clean.`);
  if (r.calcChainRemoved) extras.push('Calculation chain cache removed (Excel rebuilds it).');
  if (r.thumbnailRemoved) extras.push('Preview thumbnail removed.');
  if (r.printerSettingsRemoved.length) extras.push(`${plural(r.printerSettingsRemoved.length, 'unused printer setting', 'unused printer settings')} removed.`);
  if (r.namedStylesRemoved) extras.push(`${plural(r.namedStylesRemoved, 'unused named cell style', 'unused named cell styles')} removed.`);
  setChildren(byId('result-extras'), ...extras.map((t) => h('li', {}, t)));

  setChildren(
    byId('result-notices'),
    r.notices.length
      ? h('div', { class: 'alert alert-info' }, h('p', { class: 'alert-title' }, 'Good to know'), h('ul', {}, ...r.notices.map((n) => h('li', {}, n))))
      : null,
  );
  renderRisks(byId('result-risks'), r.rangesAtRisk);
}

// ---- History -----------------------------------------------------------------

export interface HistoryHandlers {
  download(entry: HistoryEntry): void;
  open(entry: HistoryEntry): void;
}

export function isAvailable(entry: HistoryEntry, now: Date): boolean {
  return entry.status === 'done' && entry.expiresAt !== null && Date.parse(entry.expiresAt) > now.getTime();
}

export function renderHistory(entries: HistoryEntry[], now: Date, handlers: HistoryHandlers): void {
  byId('history-empty').hidden = entries.length > 0;
  byId('history-clear').hidden = entries.length === 0;
  setChildren(
    byId('history-list'),
    ...entries.map((e) => {
      const meta =
        e.status === 'done' && e.outputBytes !== null && e.savedPercent !== null
          ? h('p', { class: 'history-meta' }, `${formatDateTime(e.finishedAt)} · ${formatBytes(e.inputBytes)} → ${formatBytes(e.outputBytes)} (${formatPercent(Math.max(0, e.savedPercent))} smaller)`)
          : h('p', { class: 'history-meta' }, `${formatDateTime(e.finishedAt)} · `, h('span', { class: 'history-failed' }, 'Failed'), e.errorMessage ? `: ${e.errorMessage}` : '');

      let actions: HTMLElement;
      if (isAvailable(e, now)) {
        const download = h('a', { href: `/api/jobs/${encodeURIComponent(e.jobId)}/download`, 'aria-label': `Download ${e.fileName}` }, 'Download');
        download.addEventListener('click', (ev) => {
          ev.preventDefault();
          handlers.download(e);
        });
        const open = h('a', { href: `#/jobs/${encodeURIComponent(e.jobId)}`, 'aria-label': `Details for ${e.fileName}` }, 'Details');
        open.addEventListener('click', (ev) => {
          ev.preventDefault();
          handlers.open(e);
        });
        actions = h('div', { class: 'history-actions' }, download, open);
      } else {
        actions = h('span', { class: 'history-expired' }, e.status === 'done' ? wording().historyGone : '');
      }
      return h('li', {}, h('div', { class: 'history-main' }, h('p', { class: 'history-name' }, e.fileName), meta), actions);
    }),
  );
}
