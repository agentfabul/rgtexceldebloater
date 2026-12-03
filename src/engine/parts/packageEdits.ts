import type { RuleOptions } from '../rules.js';
import type { ZipReader } from '../zip/reader.js';
import {
  parseRelationships,
  relTypeIs,
  sourcePartOfRels,
  type PackageInfo,
  type Relationship,
} from '../opc/package.js';
import { removeSpans } from '../xml/tags.js';
import { pruneUnusedNamedStyles } from './styles.js';

export interface PackageEdits {
  /** Zip entry names (exact) that are removed from the output. */
  dropParts: Set<string>;
  /** Zip entry name -> new text for small XML parts that are rewritten. */
  replacements: Map<string, string>;
  calcChainRemoved: boolean;
  thumbnailRemoved: boolean;
  printerSettingsRemoved: string[];
  namedStylesRemoved: number;
}

function removeRels(xml: string, rels: Relationship[]): string {
  return removeSpans(xml, rels);
}

function removeOverrides(pkg: PackageInfo, xml: string, partNames: Set<string>): string {
  const spans = pkg.overrides.filter((o) => partNames.has(o.partName.replace(/^\//, '').toLowerCase()));
  return spans.length ? removeSpans(xml, spans) : xml;
}

async function referencedTargets(reader: ZipReader): Promise<Set<string>> {
  const refs = new Set<string>();
  for (const e of reader.entries) {
    if (!e.name.toLowerCase().endsWith('.rels')) continue;
    const xml = await reader.readText(e, 64 * 1024 * 1024);
    for (const r of parseRelationships(xml, sourcePartOfRels(e.name))) {
      if (!r.external) refs.add(r.part.toLowerCase());
    }
  }
  return refs;
}

/** Decides which package-level parts to drop or rewrite for the CALC_CHAIN and METADATA rules. */
export async function planPackageEdits(reader: ZipReader, pkg: PackageInfo, rules: RuleOptions): Promise<PackageEdits> {
  const edits: PackageEdits = {
    dropParts: new Set(),
    replacements: new Map(),
    calcChainRemoved: false,
    thumbnailRemoved: false,
    printerSettingsRemoved: [],
    namedStylesRemoved: 0,
  };
  const droppedLower = new Set<string>();
  let workbookRels = pkg.workbookRelsXml;
  let rootRels = pkg.rootRelsXml;
  const drop = (part: string): void => {
    const entry = reader.find(part);
    if (entry) {
      edits.dropParts.add(entry.name);
      droppedLower.add(entry.name.toLowerCase());
    }
  };

  if (rules.CALC_CHAIN) {
    const rels = pkg.workbookRels.filter((r) => relTypeIs(r, 'calcChain'));
    const parts = new Set(rels.filter((r) => !r.external).map((r) => r.part));
    for (const o of pkg.overrides) {
      if (/calcChain\+xml$/i.test(o.contentType)) parts.add(o.partName.replace(/^\//, ''));
    }
    for (const p of parts) drop(p);
    if (rels.length) workbookRels = removeRels(workbookRels, rels);
    edits.calcChainRemoved = rels.length > 0 || droppedLower.size > 0;
  }

  if (rules.METADATA) {
    const thumbs = pkg.rootRels.filter((r) => relTypeIs(r, 'thumbnail') && !r.external);
    for (const t of thumbs) drop(t.part);
    if (thumbs.length) {
      rootRels = removeRels(rootRels, thumbs);
      edits.thumbnailRemoved = true;
    }

    const printerParts = reader.entries.filter((e) => /(^|\/)printerSettings\/[^/]+$/i.test(e.name));
    if (printerParts.length) {
      const refs = await referencedTargets(reader);
      for (const p of printerParts) {
        if (!refs.has(p.name.toLowerCase())) {
          drop(p.name);
          edits.printerSettingsRemoved.push(p.name);
        }
      }
    }

    const stylesRel = pkg.workbookRels.find((r) => relTypeIs(r, 'styles') && !r.external);
    const stylesEntry = stylesRel ? reader.find(stylesRel.part) : undefined;
    if (stylesEntry) {
      const pruned = pruneUnusedNamedStyles(await reader.readText(stylesEntry));
      if (pruned) {
        edits.replacements.set(stylesEntry.name, pruned.xml);
        edits.namedStylesRemoved = pruned.removedNamedStyles;
      }
    }
  }

  if (workbookRels !== pkg.workbookRelsXml) {
    const e = reader.find(pkg.workbookRelsPath);
    if (e) edits.replacements.set(e.name, workbookRels);
  }
  if (rootRels !== pkg.rootRelsXml) {
    const e = reader.find(pkg.rootRelsPath);
    if (e) edits.replacements.set(e.name, rootRels);
  }
  if (droppedLower.size) {
    const ct = removeOverrides(pkg, pkg.contentTypesXml, droppedLower);
    if (ct !== pkg.contentTypesXml) {
      const e = reader.find('[Content_Types].xml');
      if (e) edits.replacements.set(e.name, ct);
    }
  }
  return edits;
}
