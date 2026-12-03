/**
 * Byte-faithful helpers for working on raw XML text without re-serialising it.
 * Everything here operates on JS strings and returns indices or new tag strings,
 * so untouched text is always copied verbatim.
 */

/**
 * Finds the index just past the `>` that closes the markup starting at `lt`
 * (which must point at `<`). Attribute values may legally contain `>`, so quotes
 * are tracked. Returns -1 if the tag is not complete within `s`.
 */
export function findTagEnd(s: string, lt: number): number {
  let quote = 0;
  for (let i = lt + 1; i < s.length; i++) {
    const ch = s.charCodeAt(i);
    if (quote !== 0) {
      if (ch === quote) quote = 0;
    } else if (ch === 0x22 /* " */ || ch === 0x27 /* ' */) {
      quote = ch;
    } else if (ch === 0x3e /* > */) {
      return i + 1;
    }
  }
  return -1;
}

/** Returns the qualified name of the tag starting at `lt` (after `<` or `</`). */
export function tagName(s: string, lt: number, end: number): string {
  let i = lt + 1;
  if (s.charCodeAt(i) === 0x2f /* / */) i++;
  const start = i;
  while (i < end) {
    const ch = s.charCodeAt(i);
    if (ch === 0x20 || ch === 0x09 || ch === 0x0a || ch === 0x0d || ch === 0x2f || ch === 0x3e) break;
    i++;
  }
  return s.slice(start, i);
}

export function localName(qname: string): string {
  const colon = qname.indexOf(':');
  return colon < 0 ? qname : qname.slice(colon + 1);
}

export function isSelfClosingTag(tag: string): boolean {
  return tag.charCodeAt(tag.length - 2) === 0x2f;
}

const ATTR_RE = /([^\s=/<>"']+)\s*=\s*(?:"([^"]*)"|'([^']*)')/g;

/** Parses attributes of a start tag (raw values, entities not decoded). */
export function parseAttributes(tag: string): Map<string, string> {
  const out = new Map<string, string>();
  const nameEnd = tag.search(/[\s/>]/);
  ATTR_RE.lastIndex = nameEnd < 0 ? tag.length : nameEnd;
  let m: RegExpExecArray | null;
  while ((m = ATTR_RE.exec(tag)) !== null) {
    out.set(m[1] as string, m[2] ?? m[3] ?? '');
  }
  return out;
}

function attrRegex(name: string): RegExp {
  const escaped = name.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  return new RegExp(`(\\s)${escaped}(\\s*=\\s*)(?:"([^"]*)"|'([^']*)')`);
}

const attrRegexCache = new Map<string, RegExp>();
function cachedAttrRegex(name: string): RegExp {
  let re = attrRegexCache.get(name);
  if (!re) {
    re = attrRegex(name);
    attrRegexCache.set(name, re);
  }
  return re;
}

/** Reads one attribute (raw value) from a start tag, or undefined. */
export function getAttribute(tag: string, name: string): string | undefined {
  const m = cachedAttrRegex(name).exec(tag);
  if (!m) return undefined;
  return m[3] ?? m[4] ?? '';
}

/** Returns the tag with the attribute's value replaced (quote style preserved). */
export function setAttribute(tag: string, name: string, value: string): string {
  const re = cachedAttrRegex(name);
  const m = re.exec(tag);
  if (!m) return tag;
  const quote = m[3] !== undefined ? '"' : "'";
  const replacement = `${m[1]}${name}${m[2]}${quote}${value}${quote}`;
  return tag.slice(0, m.index) + replacement + tag.slice(m.index + m[0].length);
}

/** Returns the tag with the attribute (and its leading whitespace) removed. */
export function removeAttribute(tag: string, name: string): string {
  const re = cachedAttrRegex(name);
  const m = re.exec(tag);
  if (!m) return tag;
  return tag.slice(0, m.index) + tag.slice(m.index + m[0].length);
}

/** Inserts an attribute right after the tag name. */
export function insertAttribute(tag: string, name: string, value: string): string {
  const nameEnd = tag.search(/[\s/>]/);
  return `${tag.slice(0, nameEnd)} ${name}="${value}"${tag.slice(nameEnd)}`;
}

/** Converts `<x ...>` into `<x .../>`. */
export function toSelfClosing(tag: string): string {
  if (isSelfClosingTag(tag)) return tag;
  return `${tag.slice(0, -1).replace(/\s+$/, '')}/>`;
}

export function isXmlWhitespace(s: string, start = 0, end = s.length): boolean {
  for (let i = start; i < end; i++) {
    const ch = s.charCodeAt(i);
    if (ch !== 0x20 && ch !== 0x09 && ch !== 0x0a && ch !== 0x0d) return false;
  }
  return true;
}

export interface TagInfo {
  start: number;
  end: number;
  raw: string;
  qname: string;
  local: string;
  kind: 'start' | 'end' | 'empty' | 'other';
}

/**
 * Iterates every tag of a complete, small XML document (rels, content types, styles).
 * Comments, CDATA and processing instructions are reported as kind 'other'.
 */
export function* iterateTags(xml: string): Generator<TagInfo> {
  let pos = 0;
  while (true) {
    const lt = xml.indexOf('<', pos);
    if (lt < 0) return;
    const next = xml.charCodeAt(lt + 1);
    let end: number;
    if (xml.startsWith('<!--', lt)) {
      end = endOf(xml, lt, '-->');
      yield { start: lt, end, raw: xml.slice(lt, end), qname: '', local: '', kind: 'other' };
    } else if (xml.startsWith('<![CDATA[', lt)) {
      end = endOf(xml, lt, ']]>');
      yield { start: lt, end, raw: xml.slice(lt, end), qname: '', local: '', kind: 'other' };
    } else if (next === 0x3f /* ? */ || next === 0x21 /* ! */) {
      end = findTagEnd(xml, lt);
      if (end < 0) throw new Error('Unterminated markup');
      yield { start: lt, end, raw: xml.slice(lt, end), qname: '', local: '', kind: 'other' };
    } else {
      end = findTagEnd(xml, lt);
      if (end < 0) throw new Error('Unterminated tag');
      const raw = xml.slice(lt, end);
      const qname = tagName(xml, lt, end);
      const kind = next === 0x2f ? 'end' : isSelfClosingTag(raw) ? 'empty' : 'start';
      yield { start: lt, end, raw, qname, local: localName(qname), kind };
    }
    pos = end;
  }
}

function endOf(xml: string, from: number, terminator: string): number {
  const i = xml.indexOf(terminator, from);
  if (i < 0) throw new Error(`Unterminated ${terminator}`);
  return i + terminator.length;
}

/** Spans of all elements with the given local name (self-closing or with content). */
export interface ElementSpan {
  start: number;
  end: number;
  startTag: string;
  attrs: Map<string, string>;
}

export function findElements(xml: string, local: string): ElementSpan[] {
  const out: ElementSpan[] = [];
  let open: { start: number; startTag: string; depth: number } | null = null;
  let depth = 0;
  for (const t of iterateTags(xml)) {
    if (t.kind === 'other') continue;
    if (t.kind === 'start') depth++;
    if (open === null) {
      if (t.local === local && t.kind === 'empty') {
        out.push({ start: t.start, end: t.end, startTag: t.raw, attrs: parseAttributes(t.raw) });
      } else if (t.local === local && t.kind === 'start') {
        open = { start: t.start, startTag: t.raw, depth };
      }
    } else if (t.kind === 'end' && t.local === local && depth === open.depth) {
      out.push({ start: open.start, end: t.end, startTag: open.startTag, attrs: parseAttributes(open.startTag) });
      open = null;
    }
    if (t.kind === 'end') depth--;
  }
  return out;
}

/** Removes the given spans (sorted or not) from a string, plus whitespace-only text right before each. */
export function removeSpans(xml: string, spans: ReadonlyArray<{ start: number; end: number }>): string {
  const sorted = [...spans].sort((a, b) => a.start - b.start);
  let out = '';
  let pos = 0;
  for (const s of sorted) {
    let start = s.start;
    while (start > pos && /\s/.test(xml.charAt(start - 1))) start--;
    out += xml.slice(pos, start);
    pos = s.end;
  }
  return out + xml.slice(pos);
}
