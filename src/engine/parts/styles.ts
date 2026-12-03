import { findElements, iterateTags, parseAttributes, removeSpans, setAttribute } from '../xml/tags.js';

interface Child {
  start: number;
  end: number;
  startTag: string;
  attrs: Map<string, string>;
}

interface Section {
  start: number;
  end: number;
  startTag: string;
  xml: string;
  children: Child[];
}

/** Direct children (offsets relative to the section string) of an element string. */
function directChildren(sectionXml: string): Child[] {
  const out: Child[] = [];
  let depth = 0;
  let open: { start: number; startTag: string } | null = null;
  for (const t of iterateTags(sectionXml)) {
    if (t.kind === 'other') continue;
    if (t.kind === 'start') {
      depth++;
      if (depth === 2) open = { start: t.start, startTag: t.raw };
    } else if (t.kind === 'empty') {
      if (depth === 1) out.push({ start: t.start, end: t.end, startTag: t.raw, attrs: parseAttributes(t.raw) });
    } else {
      if (depth === 2 && open) {
        out.push({ start: open.start, end: t.end, startTag: open.startTag, attrs: parseAttributes(open.startTag) });
        open = null;
      }
      depth--;
    }
  }
  return out;
}

function section(xml: string, local: string): Section | null {
  const found = findElements(xml, local);
  if (found.length !== 1) return null;
  const el = found[0] as (typeof found)[number];
  const sxml = xml.slice(el.start, el.end);
  return { start: el.start, end: el.end, startTag: el.startTag, xml: sxml, children: directChildren(sxml) };
}

/** Rewrites the given attribute on selected children and removes others, then fixes `count`. */
function rebuild(sec: Section, remove: Set<number>, remap: (child: Child) => string | null): string {
  let xml = sec.xml;
  // Apply attribute rewrites from the end so earlier offsets stay valid.
  const kept = sec.children.map((c, i) => ({ c, i })).filter(({ i }) => !remove.has(i));
  for (let k = kept.length - 1; k >= 0; k--) {
    const { c } = kept[k] as { c: Child; i: number };
    const nextTag = remap(c);
    if (nextTag !== null && nextTag !== c.startTag) {
      xml = xml.slice(0, c.start) + nextTag + xml.slice(c.start + c.startTag.length);
    }
  }
  // Offsets of removed children are unaffected only if no rewrite happened before them,
  // so recompute children after rewrites.
  const children = directChildren(xml);
  xml = removeSpans(xml, children.filter((_, i) => remove.has(i)));
  const startTagEnd = xml.indexOf('>') + 1;
  const startTag = xml.slice(0, startTagEnd);
  if (/\scount\s*=/.test(startTag)) {
    xml = setAttribute(startTag, 'count', String(sec.children.length - remove.size)) + xml.slice(startTagEnd);
  }
  return xml;
}

/** Checks that every xfId in cellXfs / cellStyles points at an existing cellStyleXfs entry. */
export function styleReferenceErrors(xml: string): string[] {
  const styleXfs = section(xml, 'cellStyleXfs');
  if (!styleXfs) return [];
  const n = styleXfs.children.length;
  const errors: string[] = [];
  for (const local of ['cellXfs', 'cellStyles']) {
    const sec = section(xml, local);
    if (!sec) continue;
    sec.children.forEach((c, i) => {
      const id = Number(c.attrs.get('xfId') ?? '0');
      if (!Number.isInteger(id) || id < 0 || id >= n) errors.push(`${local}[${i}] has invalid xfId ${id}`);
    });
  }
  return errors;
}

export interface StylePruneResult {
  xml: string;
  removedNamedStyles: number;
  removedStyleXfs: number;
}

/**
 * Removes named cell styles (cellStyles) that no cell format uses, and the cell style
 * formats (cellStyleXfs) that become unreferenced. Built-in styles are always kept.
 * Cell formats (cellXfs) are never removed, so `s` indices in sheets stay valid; only
 * their xfId pointers are renumbered. Returns null when there is nothing to remove or
 * the styles part looks inconsistent (then it is left untouched).
 */
export function pruneUnusedNamedStyles(xml: string): StylePruneResult | null {
  const styleXfs = section(xml, 'cellStyleXfs');
  const cellXfs = section(xml, 'cellXfs');
  const cellStyles = section(xml, 'cellStyles');
  if (!styleXfs || !cellXfs || !cellStyles) return null;
  const nStyleXfs = styleXfs.children.length;

  const xfIdOf = (c: Child): number => Number(c.attrs.get('xfId') ?? '0');
  const used = new Set<number>([0]);
  for (const xf of cellXfs.children) {
    const id = xfIdOf(xf);
    if (!Number.isInteger(id) || id < 0 || id >= nStyleXfs) return null;
    used.add(id);
  }

  const removeStyles = new Set<number>();
  const keepXf = new Set<number>(used);
  cellStyles.children.forEach((cs, i) => {
    const id = xfIdOf(cs);
    if (!Number.isInteger(id) || id < 0 || id >= nStyleXfs) {
      keepXf.add(-1); // marker: inconsistent
      return;
    }
    if (cs.attrs.has('builtinId') || used.has(id)) keepXf.add(id);
    else removeStyles.add(i);
  });
  if (keepXf.has(-1)) return null;

  const removeXfs = new Set<number>();
  for (let i = 0; i < nStyleXfs; i++) if (!keepXf.has(i)) removeXfs.add(i);
  if (removeStyles.size === 0 && removeXfs.size === 0) return null;

  const newIndex = new Map<number, number>();
  let next = 0;
  for (let i = 0; i < nStyleXfs; i++) if (!removeXfs.has(i)) newIndex.set(i, next++);

  const remapXfId = (c: Child): string | null => {
    if (!c.attrs.has('xfId')) return null;
    const mapped = newIndex.get(xfIdOf(c));
    return mapped === undefined ? null : setAttribute(c.startTag, 'xfId', String(mapped));
  };

  const replacements = [
    { sec: styleXfs, xml: rebuild(styleXfs, removeXfs, () => null) },
    { sec: cellXfs, xml: rebuild(cellXfs, new Set(), remapXfId) },
    { sec: cellStyles, xml: rebuild(cellStyles, removeStyles, remapXfId) },
  ].sort((a, b) => b.sec.start - a.sec.start);

  let out = xml;
  for (const r of replacements) out = out.slice(0, r.sec.start) + r.xml + out.slice(r.sec.end);
  return { xml: out, removedNamedStyles: removeStyles.size, removedStyleXfs: removeXfs.size };
}
