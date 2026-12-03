import yauzl from 'yauzl';
import type { Readable } from 'node:stream';
import { crc32 } from 'node:zlib';
import { CorruptFileError, UnsupportedFileError } from '../errors.js';

export interface ZipEntry {
  name: string;
  compressedSize: number;
  uncompressedSize: number;
  crc32: number;
  isDirectory: boolean;
  lastModFileTime: number;
  lastModFileDate: number;
  externalFileAttributes: number;
  versionMadeBy: number;
  raw: yauzl.Entry;
}

function openZip(path: string): Promise<yauzl.ZipFile> {
  return new Promise((resolve, reject) => {
    yauzl.open(path, { lazyEntries: true, autoClose: false, validateEntrySizes: true }, (err, zip) => {
      if (err || !zip) reject(new CorruptFileError(`Not a valid zip archive: ${err?.message ?? 'unknown error'}`, { cause: err }));
      else resolve(zip);
    });
  });
}

function readAllEntries(zip: yauzl.ZipFile): Promise<yauzl.Entry[]> {
  return new Promise((resolve, reject) => {
    const entries: yauzl.Entry[] = [];
    zip.on('entry', (entry: yauzl.Entry) => {
      entries.push(entry);
      zip.readEntry();
    });
    zip.on('end', () => resolve(entries));
    zip.on('error', (err: Error) => reject(new CorruptFileError(`Corrupt zip directory: ${err.message}`, { cause: err })));
    zip.readEntry();
  });
}

/**
 * Read-only random-access view of a zip file. Entry contents are streamed and their
 * CRC-32 and size are checked against the central directory while reading.
 */
export class ZipReader {
  readonly entries: readonly ZipEntry[];
  private readonly zip: yauzl.ZipFile;
  private readonly byLowerName: Map<string, ZipEntry>;

  private constructor(zip: yauzl.ZipFile, entries: ZipEntry[]) {
    this.zip = zip;
    this.entries = entries;
    this.byLowerName = new Map();
    for (const e of entries) {
      const key = e.name.toLowerCase();
      if (this.byLowerName.has(key)) {
        throw new CorruptFileError(`Duplicate zip entry name: ${e.name}`);
      }
      this.byLowerName.set(key, e);
    }
  }

  static async open(path: string): Promise<ZipReader> {
    const zip = await openZip(path);
    try {
      const raw = await readAllEntries(zip);
      const entries = raw.map((r): ZipEntry => {
        if (r.isEncrypted()) {
          throw new UnsupportedFileError(`Zip entry "${r.fileName}" uses zip-level encryption, which is not supported.`);
        }
        return {
          name: r.fileName,
          compressedSize: r.compressedSize,
          uncompressedSize: r.uncompressedSize,
          crc32: r.crc32,
          isDirectory: r.fileName.endsWith('/'),
          lastModFileTime: r.lastModFileTime,
          lastModFileDate: r.lastModFileDate,
          externalFileAttributes: r.externalFileAttributes,
          versionMadeBy: r.versionMadeBy,
          raw: r,
        };
      });
      return new ZipReader(zip, entries);
    } catch (err) {
      zip.close();
      throw err;
    }
  }

  /** Case-insensitive lookup (OPC part names are case-insensitive). */
  find(name: string): ZipEntry | undefined {
    return this.byLowerName.get(name.replace(/^\//, '').toLowerCase());
  }

  private openStream(entry: ZipEntry): Promise<Readable> {
    return new Promise((resolve, reject) => {
      this.zip.openReadStream(entry.raw, (err, stream) => {
        if (err || !stream) reject(new CorruptFileError(`Cannot read "${entry.name}": ${err?.message ?? 'unknown error'}`, { cause: err }));
        else resolve(stream);
      });
    });
  }

  /** Streams the decompressed bytes of an entry, verifying CRC-32 at the end. */
  async *chunks(entry: ZipEntry): AsyncGenerator<Buffer> {
    if (entry.isDirectory) return;
    const stream = await this.openStream(entry);
    let crc = 0;
    try {
      for await (const chunk of stream) {
        const buf = chunk as Buffer;
        crc = crc32(buf, crc);
        yield buf;
      }
    } catch (err) {
      if (err instanceof CorruptFileError) throw err;
      throw new CorruptFileError(`Corrupt data in "${entry.name}": ${(err as Error).message}`, { cause: err });
    } finally {
      stream.destroy();
    }
    if (crc >>> 0 !== entry.crc32 >>> 0) {
      throw new CorruptFileError(`CRC mismatch in "${entry.name}"`);
    }
  }

  async readBuffer(entry: ZipEntry, maxBytes = 256 * 1024 * 1024): Promise<Buffer> {
    if (entry.uncompressedSize > maxBytes) {
      throw new UnsupportedFileError(`Part "${entry.name}" is too large to load (${entry.uncompressedSize} bytes).`);
    }
    const parts: Buffer[] = [];
    for await (const c of this.chunks(entry)) parts.push(c);
    return Buffer.concat(parts);
  }

  async readText(entry: ZipEntry, maxBytes?: number): Promise<string> {
    const buf = await this.readBuffer(entry, maxBytes);
    return decodeUtf8Strict(buf, entry.name);
  }

  close(): void {
    this.zip.close();
  }
}

export function decodeUtf8Strict(buf: Buffer, partName: string): string {
  assertUtf8Prefix(buf, partName);
  try {
    return new TextDecoder('utf-8', { fatal: true, ignoreBOM: true }).decode(buf);
  } catch {
    throw new CorruptFileError(`Part "${partName}" is not valid UTF-8.`);
  }
}

/** Rejects UTF-16 encoded XML parts (Excel always writes UTF-8). */
export function assertUtf8Prefix(buf: Buffer, partName: string): void {
  if (buf.length >= 2) {
    const b0 = buf[0];
    const b1 = buf[1];
    if ((b0 === 0xff && b1 === 0xfe) || (b0 === 0xfe && b1 === 0xff) || (b0 === 0x3c && b1 === 0x00) || (b0 === 0x00 && b1 === 0x3c)) {
      throw new UnsupportedFileError(`Part "${partName}" is UTF-16 encoded, which is not supported.`);
    }
  }
}
