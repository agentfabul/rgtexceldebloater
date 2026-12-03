import { extname } from 'node:path';
import type { WorkbookExtension } from './types.js';

const MAX_BASE_LENGTH = 150;

/**
 * Reduces a client-supplied file name to a safe display name: no folders, no control
 * or reserved characters, bounded length. It is only ever used for display and as the
 * download name, never as a file system path.
 */
export function sanitizeFileName(raw: string): string {
  const leaf = raw.split(/[\\/]/).pop() ?? '';
  const cleaned = leaf.replace(/[\u0000-\u001f\u007f<>:"|?*]/g, '').trim();
  const ext = extname(cleaned);
  const base = cleaned.slice(0, cleaned.length - ext.length).trim().slice(0, MAX_BASE_LENGTH) || 'workbook';
  return `${base}${ext}`;
}

/** `<originalName>_debloated<ext>`; the extension is kept so .xlsm stays .xlsm. */
export function debloatedFileName(originalName: string, ext: WorkbookExtension): string {
  const base = originalName.slice(0, originalName.length - extname(originalName).length) || 'workbook';
  return `${base}_debloated${ext}`;
}

export const CONTENT_TYPES: Record<WorkbookExtension, string> = {
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  '.xlsm': 'application/vnd.ms-excel.sheet.macroEnabled.12',
};
