import { CorruptFileError } from '../errors.js';
import { assertUtf8Prefix, type ZipEntry, type ZipReader } from './reader.js';

/**
 * Streams an entry as strictly-decoded UTF-8 text. Invalid UTF-8 is rejected rather
 * than replaced, so re-encoding the text reproduces the original bytes exactly.
 */
export async function forEachTextChunk(
  reader: ZipReader,
  entry: ZipEntry,
  fn: (text: string, raw: Buffer) => void | Promise<void>,
): Promise<void> {
  const decoder = new TextDecoder('utf-8', { fatal: true, ignoreBOM: true });
  let first = true;
  const decode = (buf?: Buffer): string => {
    try {
      return buf ? decoder.decode(buf, { stream: true }) : decoder.decode();
    } catch {
      throw new CorruptFileError(`Part "${entry.name}" is not valid UTF-8.`);
    }
  };
  for await (const raw of reader.chunks(entry)) {
    if (first) {
      assertUtf8Prefix(raw, entry.name);
      first = false;
    }
    const text = decode(raw);
    await fn(text, raw);
  }
  const tail = decode();
  if (tail) await fn(tail, Buffer.alloc(0));
}
