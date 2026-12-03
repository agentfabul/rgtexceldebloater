/** Display formatting. Pure functions (no DOM), unit-tested under Node. */

const KB = 1024;
const MB = KB * 1024;
const GB = MB * 1024;

export function formatBytes(bytes: number, locale?: string): string {
  const fmt = (value: number, digits: number) => value.toLocaleString(locale, { maximumFractionDigits: digits });
  if (bytes < KB) return `${fmt(bytes, 0)} B`;
  if (bytes < MB) return `${fmt(bytes / KB, 1)} KB`;
  if (bytes < GB) return `${fmt(bytes / MB, bytes < 10 * MB ? 2 : 1)} MB`;
  return `${fmt(bytes / GB, 2)} GB`;
}

export function formatCount(n: number, locale?: string): string {
  return n.toLocaleString(locale);
}

/** 99.854 -> "99.85%"; 12 -> "12%". */
export function formatPercent(percent: number, locale?: string): string {
  return `${percent.toLocaleString(locale, { maximumFractionDigits: 2 })}%`;
}

export function formatTime(iso: string, locale?: string): string {
  return new Date(iso).toLocaleTimeString(locale, { hour: '2-digit', minute: '2-digit' });
}

export function formatDateTime(iso: string, locale?: string): string {
  return new Date(iso).toLocaleString(locale, { dateStyle: 'medium', timeStyle: 'short' });
}

/** "3 KB file" style pluralisation helper. */
export function plural(n: number, one: string, many: string, locale?: string): string {
  return `${formatCount(n, locale)} ${n === 1 ? one : many}`;
}
