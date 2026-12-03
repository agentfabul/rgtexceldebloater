import { closeSync, openSync, writeSync } from 'node:fs';
import { once } from 'node:events';
import { finished } from 'node:stream/promises';
import { constants as zc, crc32, createDeflateRaw } from 'node:zlib';
import { LimitExceededError } from '../errors.js';

export interface EntryMeta {
  lastModFileTime: number;
  lastModFileDate: number;
  externalFileAttributes?: number;
}

export interface EntrySink {
  write(data: Buffer | string): Promise<void>;
}

export interface WrittenEntry {
  name: string;
  crc32: number;
  uncompressedSize: number;
  compressedSize: number;
}

interface CentralRecord extends WrittenEntry {
  nameBytes: Buffer;
  flags: number;
  method: number;
  meta: EntryMeta;
  localHeaderOffset: number;
}

const MAX_U32 = 0xffffffff;
const WRITE_BUFFER_BYTES = 1024 * 1024;
const DEFLATE = 8;
const STORE = 0;

/**
 * Minimal zip writer: every file entry is DEFLATE level 9. Sizes and CRC are written
 * into the local header after the data is compressed (positional write), so no data
 * descriptors are used and the archive is maximally compatible with Excel.
 * Zip64 is intentionally not supported; exceeding 4 GB raises LimitExceededError.
 */
export class ZipWriter {
  private readonly fd: number;
  private offset = 0;
  private readonly records: CentralRecord[] = [];
  private closed = false;

  private constructor(fd: number) {
    this.fd = fd;
  }

  static create(path: string): ZipWriter {
    return new ZipWriter(openSync(path, 'w'));
  }

  get bytesWritten(): number {
    return this.offset;
  }

  async addEntry(name: string, meta: EntryMeta, produce: (sink: EntrySink) => Promise<void>): Promise<WrittenEntry> {
    const nameBytes = Buffer.from(name, 'utf8');
    const flags = isAscii(name) ? 0 : 0x0800;
    const headerOffset = this.offset;
    this.writeAt(localHeader(nameBytes, flags, DEFLATE, meta, 0, 0, 0), headerOffset);
    let dataPos = headerOffset + 30 + nameBytes.length;

    const deflate = createDeflateRaw({ level: 9, memLevel: 9, chunkSize: 64 * 1024, strategy: zc.Z_DEFAULT_STRATEGY });
    let pending: Buffer[] = [];
    let pendingBytes = 0;
    let compressedSize = 0;
    let crc = 0;
    let uncompressedSize = 0;
    let failure: Error | undefined;

    const flushPending = (): void => {
      if (pendingBytes === 0) return;
      const buf = pending.length === 1 ? (pending[0] as Buffer) : Buffer.concat(pending, pendingBytes);
      this.writeAt(buf, dataPos);
      dataPos += buf.length;
      pending = [];
      pendingBytes = 0;
    };
    deflate.on('data', (chunk: Buffer) => {
      compressedSize += chunk.length;
      pending.push(chunk);
      pendingBytes += chunk.length;
      if (pendingBytes >= WRITE_BUFFER_BYTES) flushPending();
    });
    deflate.on('error', (err: Error) => {
      failure = err;
    });

    const sink: EntrySink = {
      write: async (data) => {
        if (failure) throw failure;
        const buf = typeof data === 'string' ? Buffer.from(data, 'utf8') : data;
        if (buf.length === 0) return;
        crc = crc32(buf, crc);
        uncompressedSize += buf.length;
        if (!deflate.write(buf)) await once(deflate, 'drain');
      },
    };

    await produce(sink);
    deflate.end();
    await finished(deflate);
    if (failure) throw failure;
    flushPending();

    if (uncompressedSize > MAX_U32 || compressedSize > MAX_U32 || dataPos > MAX_U32) {
      throw new LimitExceededError(`Output entry "${name}" exceeds the 4 GB zip limit (zip64 is not supported).`);
    }
    crc = crc >>> 0;
    this.writeAt(localHeader(nameBytes, flags, DEFLATE, meta, crc, compressedSize, uncompressedSize), headerOffset);
    this.offset = dataPos;
    const record: CentralRecord = {
      name, nameBytes, flags, method: DEFLATE, meta, localHeaderOffset: headerOffset,
      crc32: crc, compressedSize, uncompressedSize,
    };
    this.records.push(record);
    return { name, crc32: crc, compressedSize, uncompressedSize };
  }

  addBuffer(name: string, meta: EntryMeta, data: Buffer | string): Promise<WrittenEntry> {
    return this.addEntry(name, meta, (sink) => sink.write(data));
  }

  addDirectory(name: string, meta: EntryMeta): void {
    const nameBytes = Buffer.from(name, 'utf8');
    const flags = isAscii(name) ? 0 : 0x0800;
    const headerOffset = this.offset;
    const header = localHeader(nameBytes, flags, STORE, meta, 0, 0, 0);
    this.writeAt(header, headerOffset);
    this.offset += header.length;
    this.records.push({
      name, nameBytes, flags, method: STORE, meta, localHeaderOffset: headerOffset,
      crc32: 0, compressedSize: 0, uncompressedSize: 0,
    });
  }

  finish(): void {
    if (this.records.length > 0xffff) {
      throw new LimitExceededError('Output has more than 65,535 zip entries (zip64 is not supported).');
    }
    const cdStart = this.offset;
    for (const r of this.records) {
      const buf = centralHeader(r);
      this.writeAt(buf, this.offset);
      this.offset += buf.length;
    }
    const cdSize = this.offset - cdStart;
    if (this.offset > MAX_U32) throw new LimitExceededError('Output exceeds the 4 GB zip limit.');
    const eocd = Buffer.alloc(22);
    eocd.writeUInt32LE(0x06054b50, 0);
    eocd.writeUInt16LE(this.records.length, 8);
    eocd.writeUInt16LE(this.records.length, 10);
    eocd.writeUInt32LE(cdSize, 12);
    eocd.writeUInt32LE(cdStart, 16);
    this.writeAt(eocd, this.offset);
    this.offset += eocd.length;
    this.close();
  }

  close(): void {
    if (this.closed) return;
    this.closed = true;
    closeSync(this.fd);
  }

  private writeAt(buf: Buffer, position: number): void {
    let written = 0;
    while (written < buf.length) {
      written += writeSync(this.fd, buf, written, buf.length - written, position + written);
    }
  }
}

function isAscii(s: string): boolean {
  return /^[\x20-\x7e]*$/.test(s);
}

function localHeader(name: Buffer, flags: number, method: number, meta: EntryMeta, crc: number, csize: number, usize: number): Buffer {
  const h = Buffer.alloc(30 + name.length);
  h.writeUInt32LE(0x04034b50, 0);
  h.writeUInt16LE(20, 4);
  h.writeUInt16LE(flags, 6);
  h.writeUInt16LE(method, 8);
  h.writeUInt16LE(meta.lastModFileTime & 0xffff, 10);
  h.writeUInt16LE(meta.lastModFileDate & 0xffff, 12);
  h.writeUInt32LE(crc >>> 0, 14);
  h.writeUInt32LE(Math.min(csize, MAX_U32), 18);
  h.writeUInt32LE(Math.min(usize, MAX_U32), 22);
  h.writeUInt16LE(name.length, 26);
  h.writeUInt16LE(0, 28);
  name.copy(h, 30);
  return h;
}

function centralHeader(r: CentralRecord): Buffer {
  const h = Buffer.alloc(46 + r.nameBytes.length);
  h.writeUInt32LE(0x02014b50, 0);
  h.writeUInt16LE(20, 4); // made by: MS-DOS, spec 2.0
  h.writeUInt16LE(20, 6);
  h.writeUInt16LE(r.flags, 8);
  h.writeUInt16LE(r.method, 10);
  h.writeUInt16LE(r.meta.lastModFileTime & 0xffff, 12);
  h.writeUInt16LE(r.meta.lastModFileDate & 0xffff, 14);
  h.writeUInt32LE(r.crc32 >>> 0, 16);
  h.writeUInt32LE(r.compressedSize, 20);
  h.writeUInt32LE(r.uncompressedSize, 24);
  h.writeUInt16LE(r.nameBytes.length, 28);
  h.writeUInt32LE((r.meta.externalFileAttributes ?? 0) >>> 0, 38);
  h.writeUInt32LE(r.localHeaderOffset, 42);
  r.nameBytes.copy(h, 46);
  return h;
}

/** DOS timestamp for "now", used for parts the tool creates or rewrites. */
export function dosTimestampNow(): EntryMeta {
  const d = new Date();
  const time = (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2);
  const date = ((Math.max(d.getFullYear(), 1980) - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
  return { lastModFileTime: time, lastModFileDate: date };
}
