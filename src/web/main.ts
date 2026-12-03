/**
 * Excel Debloater UI controller.
 * Screens: upload -> working -> analysis (rules) -> working -> result, plus error.
 * The current job lives in the URL (#/jobs/<id>), so a page refresh resumes it.
 */
import type { AnalysisView, ConfigView, JobStatusView, RuleInfo, RuleOptions } from '../shared/apiTypes.js';
import { api, ApiError } from './api.js';
import { checkFile, errorHelp, workingStep } from './describe.js';
import { byId } from './dom.js';
import { formatBytes } from './format.js';
import {
  LocalHistoryStore,
  LocalSettingsStore,
  historyEntryFor,
  memoryStorage,
  type HistoryEntry,
  type KeyValueStorage,
} from './storage.js';
import { isAvailable, readRules, renderAnalysis, renderHistory, renderResult, renderRules } from './views.js';
import { useWording, wording } from './wording.js';

type View = 'upload' | 'working' | 'analysis' | 'result' | 'error';
const VIEWS: View[] = ['upload', 'working', 'analysis', 'result', 'error'];
const POLL_MS = 400;
const POLL_QUEUED_MS = 1000;
const NETWORK_RETRIES = 5;

const state = {
  view: 'upload' as View,
  config: { maxUploadBytes: 500 * 1024 * 1024, jobTtlMinutes: 30, desktop: false } as ConfigView,
  rules: [] as RuleInfo[],
  /** Incremented to stop whatever the previous screen was waiting for. */
  token: 0,
  jobId: null as string | null,
  job: null as JobStatusView | null,
  upload: null as { abort: () => void } | null,
  analyses: new Map<string, AnalysisView>(),
};

function browserStorage(): KeyValueStorage {
  try {
    const probe = '__debloater_probe__';
    window.localStorage.setItem(probe, '1');
    window.localStorage.removeItem(probe);
    return window.localStorage;
  } catch {
    return memoryStorage();
  }
}

const storage = browserStorage();
const jobHistory = new LocalHistoryStore(storage);
let settings: LocalSettingsStore;

// ---- helpers -----------------------------------------------------------------

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

function announce(message: string): void {
  const live = byId('live');
  live.textContent = '';
  // A separate task so screen readers notice the change even when the text repeats.
  setTimeout(() => (live.textContent = message), 50);
}

function show(view: View): void {
  if (state.view === view && !byId(`view-${view}`).hidden) return;
  state.view = view;
  for (const v of VIEWS) byId(`view-${v}`).hidden = v !== view;
  byId(`view-${view}`).querySelector<HTMLElement>('h2')?.focus();
}

function defaultRules(): RuleOptions {
  return Object.fromEntries(state.rules.map((r) => [r.id, r.defaultEnabled])) as RuleOptions;
}

function jobIdFromHash(): string | null {
  const m = /^#\/jobs\/([0-9a-f-]{36})$/i.exec(location.hash);
  return m?.[1] ?? null;
}

/** Leaves the current job (it stays on the server until it expires, unless `discard`). */
function goHome(discard = false): void {
  const id = state.jobId;
  state.token++;
  state.upload?.abort();
  state.upload = null;
  state.jobId = null;
  state.job = null;
  if (discard && id) void api.deleteJob(id).catch(() => undefined);
  if (location.hash) window.history.pushState(null, '', location.pathname + location.search);
  showUpload();
}

// ---- screens -----------------------------------------------------------------

function showUpload(message?: string): void {
  const err = byId('upload-error');
  err.hidden = !message;
  err.textContent = message ?? '';
  byId<HTMLInputElement>('file-input').value = '';
  show('upload');
}

function showWorking(title: string, step: string, percent: number, fileName: string): void {
  byId('working-title').textContent = title;
  byId('working-step').textContent = step;
  byId('working-file').textContent = fileName;
  const pct = Math.max(0, Math.min(100, Math.round(percent)));
  byId<HTMLProgressElement>('working-progress').value = pct;
  byId('working-percent').textContent = `${pct}%`;
  show('working');
}

function showError(code: string, message: string, fileName?: string): void {
  byId('error-title').textContent = code === 'JOB_NOT_FOUND' ? 'This file is no longer available' : 'The file could not be processed';
  byId('error-file').textContent = fileName ?? '';
  byId('error-message').textContent = message;
  byId('error-help').textContent = errorHelp(code);
  show('error');
  announce(message);
}

async function showAnalysis(job: JobStatusView, token: number): Promise<void> {
  let analysis = state.analyses.get(job.id);
  if (!analysis) {
    analysis = await api.analysis(job.id);
    state.analyses.set(job.id, analysis);
  }
  if (token !== state.token) return;
  renderAnalysis(job, analysis);
  renderRules(state.rules, { ...defaultRules(), ...(settings.loadRules() ?? {}), ...(job.rules ?? {}) });
  const btn = byId<HTMLButtonElement>('debloat-btn');
  btn.disabled = false;
  btn.textContent = 'Debloat';
  show('analysis');
  announce('Analysis complete. Choose the clean-ups and press Debloat.');
}

function showResult(job: JobStatusView): void {
  renderResult(job, api.downloadUrl(job.id));
  show('result');
  announce(`Done. ${byId('result-title').textContent ?? ''}. Verified: all values and formulas identical.`);
}

// ---- job flow ----------------------------------------------------------------

/** Polls a job and shows the matching screen until it reaches a resting state. */
async function follow(id: string): Promise<void> {
  const token = ++state.token;
  state.jobId = id;
  let failures = 0;
  while (token === state.token) {
    let job: JobStatusView;
    try {
      job = await api.job(id);
      failures = 0;
    } catch (err) {
      if (token !== state.token) return;
      const e = toApiError(err);
      if (e.code === 'NETWORK_ERROR' && ++failures <= NETWORK_RETRIES) {
        await sleep(1000);
        continue;
      }
      showError(e.code, e.message);
      return;
    }
    if (token !== state.token) return;
    state.job = job;

    switch (job.status) {
      case 'analyzed':
        try {
          await showAnalysis(job, token);
        } catch (err) {
          const e = toApiError(err);
          showError(e.code, e.message, job.fileName);
        }
        return;
      case 'done':
        recordHistory(job);
        showResult(job);
        return;
      case 'failed':
        recordHistory(job);
        showError(job.error?.code ?? 'INTERNAL_ERROR', job.error?.message ?? 'Processing failed.', job.fileName);
        return;
      default: {
        const { title, step } = workingStep(job);
        showWorking(title, step, job.progress, job.fileName);
        await sleep(job.status === 'queued' ? POLL_QUEUED_MS : POLL_MS);
      }
    }
  }
}

function toApiError(err: unknown): ApiError {
  return err instanceof ApiError ? err : new ApiError(0, 'INTERNAL_ERROR', 'Something went wrong in the page. Reload and try again.');
}

function recordHistory(job: JobStatusView): void {
  const entry = historyEntryFor(job);
  if (!entry) return;
  jobHistory.upsert(entry);
  refreshHistory();
}

async function onFile(file: File): Promise<void> {
  const problem = checkFile(file.name, file.size, state.config.maxUploadBytes);
  if (problem) {
    showUpload(problem);
    announce(problem);
    return;
  }
  state.token++;
  showWorking(wording().uploadTitle, wording().uploadStep, 0, `${file.name} · ${formatBytes(file.size)}`);
  const upload = api.upload(file, (f) => {
    byId<HTMLProgressElement>('working-progress').value = Math.round(f * 100);
    byId('working-percent').textContent = `${Math.round(f * 100)}%`;
  });
  state.upload = upload;
  try {
    const { jobId } = await upload.done;
    state.upload = null;
    location.hash = `#/jobs/${jobId}`; // -> route() -> follow()
  } catch (err) {
    state.upload = null;
    const e = toApiError(err);
    if (e.code === 'ABORTED') return;
    showUpload(`${e.message} ${errorHelp(e.code)}`);
    announce(e.message);
  }
}

async function onDebloat(ev: SubmitEvent): Promise<void> {
  ev.preventDefault();
  const id = state.jobId;
  if (!id) return;
  const rules = readRules(state.rules);
  settings.saveRules(rules);
  const btn = byId<HTMLButtonElement>('debloat-btn');
  btn.disabled = true;
  btn.textContent = 'Starting…';
  try {
    await api.startDebloat(id, rules);
    void follow(id);
  } catch (err) {
    const e = toApiError(err);
    btn.disabled = false;
    btn.textContent = 'Debloat';
    showError(e.code, e.message, state.job?.fileName);
  }
}

// ---- history -----------------------------------------------------------------

function refreshHistory(): void {
  renderHistory(jobHistory.list(), new Date(), {
    download: (entry) => void downloadFromHistory(entry),
    open: (entry) => {
      location.hash = `#/jobs/${entry.jobId}`;
    },
  });
}

/**
 * Marks history entries whose files are gone (the server restarted, or the desktop app was
 * closed) so the list does not offer downloads that would fail.
 */
async function reconcileHistory(): Promise<void> {
  const now = new Date();
  const checks = jobHistory
    .list()
    .filter((e) => isAvailable(e, now))
    .map((e) =>
      api.job(e.jobId).then(
        () => false,
        (err: unknown) => {
          if (!(err instanceof ApiError && err.status === 404)) return false;
          jobHistory.markUnavailable(e.jobId);
          return true;
        },
      ),
    );
  if ((await Promise.all(checks)).some(Boolean)) refreshHistory();
}

/** Checks the job still exists before downloading, so an expired job gives a clear message. */
async function downloadFromHistory(entry: HistoryEntry): Promise<void> {
  try {
    const job = await api.job(entry.jobId);
    if (job.status === 'done') {
      location.assign(api.downloadUrl(entry.jobId));
      return;
    }
  } catch {
    // Treated as gone below.
  }
  jobHistory.markUnavailable(entry.jobId);
  refreshHistory();
  announce(`${entry.fileName} is no longer available on the server.`);
}

// ---- wiring ------------------------------------------------------------------

function route(): void {
  const id = jobIdFromHash();
  if (id) void follow(id);
  else if (state.view !== 'upload' || state.jobId) goHome();
}

function wireDropzone(): void {
  const zone = byId('dropzone');
  const input = byId<HTMLInputElement>('file-input');
  input.addEventListener('change', () => {
    const file = input.files?.[0];
    if (file) void onFile(file);
  });
  const stop = (e: DragEvent) => {
    e.preventDefault();
    e.stopPropagation();
  };
  zone.addEventListener('dragenter', (e) => {
    stop(e);
    zone.classList.add('is-dragover');
  });
  zone.addEventListener('dragover', (e) => {
    stop(e);
    if (e.dataTransfer) e.dataTransfer.dropEffect = 'copy';
    zone.classList.add('is-dragover');
  });
  zone.addEventListener('dragleave', (e) => {
    stop(e);
    if (!zone.contains(e.relatedTarget as Node | null)) zone.classList.remove('is-dragover');
  });
  zone.addEventListener('drop', (e) => {
    stop(e);
    zone.classList.remove('is-dragover');
    const files = e.dataTransfer?.files;
    if (!files || files.length === 0) return;
    if (files.length > 1) {
      showUpload('Drop one file at a time.');
      return;
    }
    const file = files[0];
    if (file) void onFile(file);
  });
  // A file dropped outside the zone would otherwise make the browser navigate away to open it.
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => e.preventDefault());
}

function wire(): void {
  wireDropzone();
  byId('working-cancel').addEventListener('click', () => goHome(true));
  byId<HTMLFormElement>('rules-form').addEventListener('submit', (e) => void onDebloat(e));
  byId('rules-reset').addEventListener('click', () => {
    settings.clearRules();
    renderRules(state.rules, defaultRules());
    announce('Clean-ups reset to their defaults.');
  });
  byId('analysis-start-over').addEventListener('click', () => goHome(true));
  byId('result-new').addEventListener('click', () => goHome(false));
  byId('result-change').addEventListener('click', () => {
    if (state.job) void showAnalysis(state.job, state.token);
  });
  byId('error-retry').addEventListener('click', () => goHome(true));
  byId('history-clear').addEventListener('click', () => {
    if (!window.confirm('Clear the history in this browser? Files still on the server are not affected.')) return;
    jobHistory.clear();
    refreshHistory();
    announce('History cleared.');
  });
  window.addEventListener('hashchange', route);
}

async function init(): Promise<void> {
  wire();
  refreshHistory();
  try {
    const [config, rules] = await Promise.all([api.config(), api.rules()]);
    state.config = config;
    state.rules = rules;
  } catch (err) {
    showUpload(toApiError(err).message);
    return;
  } finally {
    settings = new LocalSettingsStore(storage, state.rules.map((r) => r.id));
  }
  const words = useWording(state.config.desktop);
  byId('upload-hint').textContent = `.xlsx or .xlsm, up to ${formatBytes(state.config.maxUploadBytes)}`;
  byId('storage-assurance').textContent = words.storageAssurance(state.config.jobTtlMinutes);
  byId('history-empty').textContent = words.historyNote;
  if (state.config.desktop) document.documentElement.classList.add('is-desktop');
  refreshHistory();
  void reconcileHistory();
  route();
}

void init();
