import { posix } from 'node:path';
import { CorruptFileError, UnsupportedFileError } from '../errors.js';
import type { ZipReader } from '../zip/reader.js';
import { findElements, iterateTags, parseAttributes } from '../xml/tags.js';

export const CT_XLSX_MAIN = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
export const CT_XLSM_MAIN = 'application/vnd.ms-excel.sheet.macroEnabled.main+xml';

const SMALL_PART_LIMIT = 128 * 1024 * 1024;

export interface Relationship {
  id: string;
  type: string;
  target: string;
  external: boolean;
  /** Resolved zip part name (no leading slash); empty for external targets. */
  part: string;
  start: number;
  end: number;
}

export interface SheetInfo {
  name: string;
  sheetId: string;
  relId: string;
  part: string;
  state: string;
  index: number;
}

export interface DefinedName {
  name: string;
  localSheetId: number | null;
  formula: string;
  hidden: boolean;
}

export interface ContentTypeOverride {
  partName: string;
  contentType: string;
  start: number;
  end: number;
}

export interface PackageInfo {
  contentTypesXml: string;
  overrides: ContentTypeOverride[];
  defaults: Map<string, string>;
  rootRelsPath: string;
  rootRelsXml: string;
  rootRels: Relationship[];
  workbookPart: string;
  workbookXml: string;
  workbookRelsPath: string;
  workbookRelsXml: string;
  workbookRels: Relationship[];
  sheets: SheetInfo[];
  definedNames: DefinedName[];
  macroEnabled: boolean;
}

export function decodeXmlEntities(s: string): string {
  return s.replace(/&(#x[0-9a-fA-F]+|#[0-9]+|amp|lt|gt|quot|apos);/g, (_m, e: string) => {
    switch (e) {
      case 'amp': return '&';
      case 'lt': return '<';
      case 'gt': return '>';
      case 'quot': return '"';
      case 'apos': return "'";
      default:
        return String.fromCodePoint(e.startsWith('#x') ? parseInt(e.slice(2), 16) : parseInt(e.slice(1), 10));
    }
  });
}

/** "xl/worksheets/sheet1.xml" -> "xl/worksheets/_rels/sheet1.xml.rels"; "" -> "_rels/.rels". */
export function relsPathFor(part: string): string {
  const dir = posix.dirname(part);
  const base = posix.basename(part);
  return dir === '.' || dir === '' ? `_rels/${base}.rels` : `${dir}/_rels/${base}.rels`;
}

/** Source part a .rels file belongs to ("xl/_rels/workbook.xml.rels" -> "xl/workbook.xml"). */
export function sourcePartOfRels(relsPath: string): string {
  const m = /^(.*?)_rels\/([^/]*)\.rels$/.exec(relsPath);
  if (!m) return '';
  return `${m[1] ?? ''}${m[2] ?? ''}`;
}

export function resolveTarget(sourcePart: string, target: string): string {
  let t = target;
  try {
    t = decodeURIComponent(target);
  } catch {
    /* keep raw target when it is not valid percent-encoding */
  }
  t = t.split('#')[0] ?? t;
  if (t.startsWith('/')) return posix.normalize(t.slice(1));
  const dir = posix.dirname(sourcePart);
  return posix.normalize(dir === '.' ? t : `${dir}/${t}`);
}

export function parseRelationships(xml: string, sourcePart: string): Relationship[] {
  return findElements(xml, 'Relationship').map((el) => {
    const target = decodeXmlEntities(el.attrs.get('Target') ?? '');
    const external = (el.attrs.get('TargetMode') ?? '') === 'External';
    return {
      id: el.attrs.get('Id') ?? '',
      type: el.attrs.get('Type') ?? '',
      target,
      external,
      part: external ? '' : resolveTarget(sourcePart, target),
      start: el.start,
      end: el.end,
    };
  });
}

export function relTypeIs(rel: Relationship, suffix: string): boolean {
  return rel.type.endsWith(`/${suffix}`);
}

export function parseContentTypes(xml: string): { overrides: ContentTypeOverride[]; defaults: Map<string, string> } {
  const overrides = findElements(xml, 'Override').map((el) => ({
    partName: decodeXmlEntities(el.attrs.get('PartName') ?? ''),
    contentType: el.attrs.get('ContentType') ?? '',
    start: el.start,
    end: el.end,
  }));
  const defaults = new Map<string, string>();
  for (const el of findElements(xml, 'Default')) {
    defaults.set((el.attrs.get('Extension') ?? '').toLowerCase(), el.attrs.get('ContentType') ?? '');
  }
  return { overrides, defaults };
}

export function contentTypeOf(pkg: Pick<PackageInfo, 'overrides' | 'defaults'>, part: string): string | undefined {
  const name = `/${part}`.toLowerCase();
  const o = pkg.overrides.find((x) => x.partName.toLowerCase() === name);
  if (o) return o.contentType;
  const ext = posix.extname(part).slice(1).toLowerCase();
  return pkg.defaults.get(ext);
}

function parseSheets(workbookXml: string, rels: Relationship[]): SheetInfo[] {
  const byId = new Map(rels.map((r) => [r.id, r]));
  return findElements(workbookXml, 'sheet').map((el, index) => {
    let relId = '';
    for (const [k, v] of el.attrs) {
      if (/^[^:]+:id$/.test(k)) relId = v;
    }
    const rel = byId.get(relId);
    return {
      name: decodeXmlEntities(el.attrs.get('name') ?? `Sheet${index + 1}`),
      sheetId: el.attrs.get('sheetId') ?? '',
      relId,
      part: rel && relTypeIs(rel, 'worksheet') ? rel.part : '',
      state: el.attrs.get('state') ?? 'visible',
      index,
    };
  });
}

function parseDefinedNames(workbookXml: string): DefinedName[] {
  const out: DefinedName[] = [];
  for (const el of findElements(workbookXml, 'definedName')) {
    const inner = workbookXml.slice(el.start + el.startTag.length, el.end).replace(/<\/[^>]*>$/, '');
    const local = el.attrs.get('localSheetId');
    out.push({
      name: decodeXmlEntities(el.attrs.get('name') ?? ''),
      localSheetId: local === undefined ? null : Number(local),
      formula: decodeXmlEntities(inner),
      hidden: el.attrs.get('hidden') === '1' || el.attrs.get('hidden') === 'true',
    });
  }
  return out;
}

async function readRequired(reader: ZipReader, part: string, what: string): Promise<string> {
  const entry = reader.find(part);
  if (!entry) throw new CorruptFileError(`Missing ${what} (${part}). This does not look like an Excel workbook.`);
  return reader.readText(entry, SMALL_PART_LIMIT);
}

async function readOptional(reader: ZipReader, part: string): Promise<string | null> {
  const entry = reader.find(part);
  return entry ? reader.readText(entry, SMALL_PART_LIMIT) : null;
}

/** Reads and validates the package skeleton: content types, relationships and workbook. */
export async function loadPackage(reader: ZipReader): Promise<PackageInfo> {
  if (reader.find('xl/workbook.bin') || reader.entries.some((e) => /\.bin$/i.test(e.name) && /workbook/i.test(e.name))) {
    throw new UnsupportedFileError('Binary workbooks (.xlsb) are not supported. Save the file as .xlsx or .xlsm.');
  }
  const contentTypesXml = await readRequired(reader, '[Content_Types].xml', 'content types');
  const { overrides, defaults } = parseContentTypes(contentTypesXml);
  const rootRelsPath = '_rels/.rels';
  const rootRelsXml = await readRequired(reader, rootRelsPath, 'package relationships');
  const rootRels = parseRelationships(rootRelsXml, '');
  const officeDoc = rootRels.find((r) => relTypeIs(r, 'officeDocument') && !r.external);
  if (!officeDoc) throw new CorruptFileError('The package has no main document relationship.');
  const workbookPart = officeDoc.part;
  const mainType = contentTypeOf({ overrides, defaults }, workbookPart);
  if (mainType !== CT_XLSX_MAIN && mainType !== CT_XLSM_MAIN) {
    throw new UnsupportedFileError(
      `Unsupported workbook type (${mainType ?? 'unknown'}). Only .xlsx and .xlsm workbooks are supported.`,
    );
  }
  const workbookXml = await readRequired(reader, workbookPart, 'workbook part');
  const workbookRelsPath = relsPathFor(workbookPart);
  const workbookRelsXml = (await readOptional(reader, workbookRelsPath)) ?? '';
  const workbookRels = parseRelationships(workbookRelsXml, workbookPart);
  const sheets = parseSheets(workbookXml, workbookRels);
  for (const s of sheets) {
    if (s.part && !reader.find(s.part)) {
      throw new CorruptFileError(`Sheet "${s.name}" points to a missing part (${s.part}).`);
    }
  }
  return {
    contentTypesXml,
    overrides,
    defaults,
    rootRelsPath,
    rootRelsXml,
    rootRels,
    workbookPart,
    workbookXml,
    workbookRelsPath,
    workbookRelsXml,
    workbookRels,
    sheets,
    definedNames: parseDefinedNames(workbookXml),
    macroEnabled: mainType === CT_XLSM_MAIN,
  };
}

/** Checks that a small XML string is well-formed enough to tokenize. */
export function assertTokenizable(xml: string, part: string): void {
  try {
    for (const _ of iterateTags(xml)) { /* walk */ }
  } catch (err) {
    throw new CorruptFileError(`Part "${part}" is not well-formed XML: ${(err as Error).message}`);
  }
}

export { parseAttributes };
