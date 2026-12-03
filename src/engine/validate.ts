import { open } from 'node:fs/promises';
import { extname } from 'node:path';
import { CorruptFileError, PasswordProtectedError, UnsupportedFileError } from './errors.js';

export const SUPPORTED_EXTENSIONS = ['.xlsx', '.xlsm'] as const;

const CFB_MAGIC = Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]);
const ZIP_LOCAL = Buffer.from([0x50, 0x4b, 0x03, 0x04]);
const ZIP_EMPTY = Buffer.from([0x50, 0x4b, 0x05, 0x06]);
const ENCRYPTED_MARKERS = ['EncryptedPackage', 'EncryptionInfo'].map((s) => Buffer.from(s, 'utf16le'));

/** Rejects file names that are not .xlsx / .xlsm. */
export function assertSupportedExtension(fileName: string): void {
  const ext = extname(fileName).toLowerCase();
  if (!(SUPPORTED_EXTENSIONS as readonly string[]).includes(ext)) {
    if (ext === '.xls') throw new UnsupportedFileError('Legacy .xls files are not supported. Save the file as .xlsx in Excel first.');
    if (ext === '.xlsb') throw new UnsupportedFileError('Binary .xlsb files are not supported. Save the file as .xlsx in Excel first.');
    throw new UnsupportedFileError(`Unsupported file type "${ext || '(none)'}". Only .xlsx and .xlsm are accepted.`);
  }
}

/**
 * Checks the file signature before any zip parsing:
 * - an OLE compound file containing an EncryptedPackage stream is a password-protected workbook,
 * - any other OLE compound file is a legacy .xls,
 * - anything that is not a zip is corrupt.
 */
export async function assertWorkbookSignature(path: string): Promise<void> {
  const fh = await open(path, 'r');
  try {
    const { size } = await fh.stat();
    if (size === 0) throw new CorruptFileError('The file is empty.');
    const head = Buffer.alloc(Math.min(size, 1024 * 1024));
    await fh.read(head, 0, head.length, 0);
    if (head.subarray(0, 8).equals(CFB_MAGIC)) {
      if (ENCRYPTED_MARKERS.some((m) => head.includes(m))) throw new PasswordProtectedError();
      throw new UnsupportedFileError('This is a legacy binary Excel file (.xls), not .xlsx/.xlsm. Save it as .xlsx in Excel first.');
    }
    if (head.subarray(0, 4).equals(ZIP_EMPTY)) throw new CorruptFileError('The file is an empty zip archive.');
    if (!head.subarray(0, 4).equals(ZIP_LOCAL)) {
      throw new CorruptFileError('The file is not a valid .xlsx/.xlsm workbook (it is not a zip archive).');
    }
  } finally {
    await fh.close();
  }
}
