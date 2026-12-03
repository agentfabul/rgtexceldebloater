import { strFromU8, unzipSync } from 'fflate';

/**
 * Independent oracle for the property tests: extracts every valued cell with plain
 * regular expressions (deliberately sharing no code with the engine).
 * Key: "<sheet part>!<ref>", value: full cell markup minus the r attribute.
 */
export function valuedCells(xlsx: Uint8Array): Map<string, string> {
  const files = unzipSync(xlsx);
  const out = new Map<string, string>();
  for (const [name, data] of Object.entries(files)) {
    if (!/^xl\/worksheets\/[^/]+\.xml$/.test(name)) continue;
    const xml = strFromU8(data);
    const cellRe = /<c\b([^>]*?)(\/>|>([\s\S]*?)<\/c>)/g;
    let m: RegExpExecArray | null;
    while ((m = cellRe.exec(xml)) !== null) {
      const attrs = m[1] ?? '';
      const inner = m[3] ?? '';
      if (inner.trim() === '') continue;
      const ref = /\sr="([^"]+)"/.exec(attrs)?.[1];
      if (!ref) throw new Error(`oracle requires explicit cell refs (${name})`);
      out.set(`${name}!${ref}`, `${attrs.replace(/\sr="[^"]+"/, '')}|${inner}`);
    }
  }
  return out;
}

/** Map of every zip entry to its decompressed bytes as a hex digest-like string. */
export function partContents(xlsx: Uint8Array): Map<string, string> {
  const files = unzipSync(xlsx);
  return new Map(Object.entries(files).map(([k, v]) => [k, Buffer.from(v).toString('base64')]));
}
