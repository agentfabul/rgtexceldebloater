/**
 * Browser persistence for job history and user settings, behind interfaces so a later
 * phase can swap in a server-backed store (Supabase) without touching the screens.
 * Only metadata is stored, never file contents.
 */
import type { JobStatusView, RuleId, RuleOptions } from '../shared/apiTypes.js';

/** The subset of the Web Storage API used here (localStorage satisfies it). */
export interface KeyValueStorage {
  getItem(key: string): string | null;
  setItem(key: string, value: string): void;
  removeItem(key: string): void;
}

export interface HistoryEntry {
  jobId: string;
  fileName: string;
  status: 'done' | 'failed';
  inputBytes: number;
  outputBytes: number | null;
  savedPercent: number | null;
  errorMessage: string | null;
  finishedAt: string;
  /** When the server deletes the files; the download link is hidden after this. */
  expiresAt: string | null;
}

export interface HistoryStore {
  list(): HistoryEntry[];
  /** Inserts or replaces the entry with the same jobId and moves it to the top. */
  upsert(entry: HistoryEntry): void;
  /** Marks an entry's files as gone (no download offered), keeping its place in the list. */
  markUnavailable(jobId: string): void;
  clear(): void;
}

export interface SettingsStore {
  /** Saved rule choices, or null when the user never changed them. */
  loadRules(): Partial<RuleOptions> | null;
  saveRules(rules: RuleOptions): void;
  clearRules(): void;
}

const HISTORY_KEY = 'excel-debloater:history:v1';
const RULES_KEY = 'excel-debloater:rules:v1';
export const MAX_HISTORY = 50;

function readJson(storage: KeyValueStorage, key: string): unknown {
  try {
    const raw = storage.getItem(key);
    return raw === null ? null : (JSON.parse(raw) as unknown);
  } catch {
    return null; // unreadable or corrupted: treat as empty
  }
}

function writeJson(storage: KeyValueStorage, key: string, value: unknown): void {
  try {
    storage.setItem(key, JSON.stringify(value));
  } catch {
    // Storage full or disabled (private mode): history is a convenience, so carry on without it.
  }
}

function isHistoryEntry(v: unknown): v is HistoryEntry {
  if (typeof v !== 'object' || v === null) return false;
  const e = v as Record<string, unknown>;
  return typeof e.jobId === 'string' && typeof e.fileName === 'string' && (e.status === 'done' || e.status === 'failed') &&
    typeof e.inputBytes === 'number' && typeof e.finishedAt === 'string';
}

export class LocalHistoryStore implements HistoryStore {
  constructor(private readonly storage: KeyValueStorage) {}

  list(): HistoryEntry[] {
    const data = readJson(this.storage, HISTORY_KEY);
    return Array.isArray(data) ? data.filter(isHistoryEntry) : [];
  }

  upsert(entry: HistoryEntry): void {
    const rest = this.list().filter((e) => e.jobId !== entry.jobId);
    writeJson(this.storage, HISTORY_KEY, [entry, ...rest].slice(0, MAX_HISTORY));
  }

  markUnavailable(jobId: string): void {
    const gone = new Date(0).toISOString();
    writeJson(this.storage, HISTORY_KEY, this.list().map((e) => (e.jobId === jobId ? { ...e, expiresAt: gone } : e)));
  }

  clear(): void {
    this.storage.removeItem(HISTORY_KEY);
  }
}

export class LocalSettingsStore implements SettingsStore {
  constructor(
    private readonly storage: KeyValueStorage,
    private readonly ruleIds: readonly RuleId[],
  ) {}

  loadRules(): Partial<RuleOptions> | null {
    const data = readJson(this.storage, RULES_KEY);
    if (typeof data !== 'object' || data === null) return null;
    const out: Partial<RuleOptions> = {};
    for (const id of this.ruleIds) {
      const v = (data as Record<string, unknown>)[id];
      if (typeof v === 'boolean') out[id] = v;
    }
    return out;
  }

  saveRules(rules: RuleOptions): void {
    writeJson(this.storage, RULES_KEY, rules);
  }

  clearRules(): void {
    this.storage.removeItem(RULES_KEY);
  }
}

/** Builds the history record for a finished job. */
export function historyEntryFor(job: JobStatusView): HistoryEntry | null {
  if (job.status !== 'done' && job.status !== 'failed') return null;
  return {
    jobId: job.id,
    fileName: job.fileName,
    status: job.status,
    inputBytes: job.inputBytes,
    outputBytes: job.result?.outputBytes ?? null,
    savedPercent: job.result?.savedPercent ?? null,
    errorMessage: job.error?.message ?? null,
    finishedAt: job.updatedAt,
    expiresAt: job.expiresAt,
  };
}

/** In-memory fallback when localStorage is unavailable (history then lasts only for this page). */
export const memoryStorage = (): KeyValueStorage => {
  const map = new Map<string, string>();
  return {
    getItem: (k) => map.get(k) ?? null,
    setItem: (k, v) => void map.set(k, v),
    removeItem: (k) => void map.delete(k),
  };
};
