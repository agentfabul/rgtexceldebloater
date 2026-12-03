import { mkdtempSync, rmSync, writeFileSync } from 'node:fs';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import { strToU8, unzipSync, zipSync, strFromU8, type Zippable } from 'fflate';

const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT_SHEET = 'application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml';

export interface CellSpec {
  ref: string;
  s?: number;
  t?: string;
  v?: string;
  f?: string;
  inline?: string;
}

export function cell(c: CellSpec): string {
  const attrs = `r="${c.ref}"${c.s !== undefined ? ` s="${c.s}"` : ''}${c.t ? ` t="${c.t}"` : ''}`;
  let inner = '';
  if (c.f !== undefined) inner += c.f === '' ? '<f t="shared" si="0"/>' : `<f>${c.f}</f>`;
  if (c.v !== undefined) inner += `<v>${c.v}</v>`;
  if (c.inline !== undefined) inner += `<is><t>${c.inline}</t></is>`;
  return inner ? `<c ${attrs}>${inner}</c>` : `<c ${attrs}/>`;
}

export function row(r: number, cells: string[] = [], extra = ''): string {
  const attrs = `r="${r}"${extra ? ` ${extra}` : ''}`;
  return cells.length ? `<row ${attrs}>${cells.join('')}</row>` : `<row ${attrs}/>`;
}

export interface SheetXmlSpec {
  dimension?: string;
  sheetFormatPr?: string;
  cols?: string;
  rows: string;
  /** Elements between sheetData and pageMargins (autoFilter, mergeCells, CF, DV...). */
  after?: string;
  /** extLst; the schema requires it to be the last child of worksheet. */
  extLst?: string;
}

export function sheetXml(spec: SheetXmlSpec): string {
  return (
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
    `<worksheet xmlns="${NS_MAIN}" xmlns:r="${NS_R}" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ` +
    `xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">` +
    (spec.dimension ? `<dimension ref="${spec.dimension}"/>` : '') +
    `<sheetViews><sheetView workbookViewId="0"><selection activeCell="A1" sqref="A1"/></sheetView></sheetViews>` +
    (spec.sheetFormatPr ?? '<sheetFormatPr defaultRowHeight="15"/>') +
    (spec.cols ?? '') +
    `<sheetData>${spec.rows}</sheetData>` +
    (spec.after ?? '') +
    `<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/>` +
    (spec.extLst ?? '') +
    `</worksheet>`
  );
}

export interface WorkbookSpec {
  sheets: { name: string; xml: string; state?: string }[];
  calcChain?: boolean;
  macro?: boolean;
  thumbnail?: boolean;
  sharedStrings?: string[];
  definedNames?: { name: string; value: string; localSheetId?: number }[];
  stylesXml?: string;
  printerSettings?: { referencedBySheet?: number }[];
}

export const DEFAULT_STYLES =
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n` +
  `<styleSheet xmlns="${NS_MAIN}"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>` +
  `<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>` +
  `<borders count="2"><border/><border><left style="thin"/></border></borders>` +
  `<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>` +
  `<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1"/></cellXfs>` +
  `<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>` +
  `<dxfs count="1"><dxf><font><b/></font></dxf></dxfs></styleSheet>`;

export const VBA_BYTES = new Uint8Array(Array.from({ length: 2048 }, (_, i) => (i * 31 + 7) % 256));
export const THUMB_BYTES = new Uint8Array(Array.from({ length: 512 }, (_, i) => (i * 17) % 256));

export function buildXlsx(spec: WorkbookSpec): Uint8Array {
  const files: Zippable = {};
  const overrides: string[] = [];
  const wbRels: string[] = [];
  const rootRels = [`<Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/>`];
  const mainCt = spec.macro
    ? 'application/vnd.ms-excel.sheet.macroEnabled.main+xml'
    : 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml';
  overrides.push(`<Override PartName="/xl/workbook.xml" ContentType="${mainCt}"/>`);

  const sheetEls = spec.sheets.map((s, i) => {
    const n = i + 1;
    files[`xl/worksheets/sheet${n}.xml`] = strToU8(s.xml);
    overrides.push(`<Override PartName="/xl/worksheets/sheet${n}.xml" ContentType="${CT_SHEET}"/>`);
    wbRels.push(`<Relationship Id="rId${n}" Type="${REL}/worksheet" Target="worksheets/sheet${n}.xml"/>`);
    return `<sheet name="${s.name}" sheetId="${n}"${s.state ? ` state="${s.state}"` : ''} r:id="rId${n}"/>`;
  });
  let nextRel = spec.sheets.length + 1;
  files['xl/styles.xml'] = strToU8(spec.stylesXml ?? DEFAULT_STYLES);
  overrides.push('<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>');
  wbRels.push(`<Relationship Id="rId${nextRel++}" Type="${REL}/styles" Target="styles.xml"/>`);

  if (spec.sharedStrings) {
    const items = spec.sharedStrings.map((t) => `<si><t>${t}</t></si>`).join('');
    files['xl/sharedStrings.xml'] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="${NS_MAIN}" count="${spec.sharedStrings.length}" uniqueCount="${spec.sharedStrings.length}">${items}</sst>`,
    );
    overrides.push('<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>');
    wbRels.push(`<Relationship Id="rId${nextRel++}" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>`);
  }
  if (spec.calcChain) {
    files['xl/calcChain.xml'] = strToU8(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="${NS_MAIN}"><c r="Z999" i="1"/><c r="B2" i="1"/></calcChain>`,
    );
    overrides.push('<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/>');
    wbRels.push(`<Relationship Id="rId${nextRel++}" Type="${REL}/calcChain" Target="calcChain.xml"/>`);
  }
  if (spec.macro) {
    files['xl/vbaProject.bin'] = VBA_BYTES;
    wbRels.push(`<Relationship Id="rId${nextRel++}" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>`);
  }
  if (spec.thumbnail) {
    files['docProps/thumbnail.jpeg'] = THUMB_BYTES;
    rootRels.push(`<Relationship Id="rId9" Type="${REL}/metadata/thumbnail" Target="docProps/thumbnail.jpeg"/>`);
  }
  (spec.printerSettings ?? []).forEach((p, i) => {
    const name = `xl/printerSettings/printerSettings${i + 1}.bin`;
    files[name] = new Uint8Array([1, 2, 3, i]);
    overrides.push(`<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings"/>`);
    if (p.referencedBySheet !== undefined) {
      files[`xl/worksheets/_rels/sheet${p.referencedBySheet}.xml.rels`] = strToU8(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
          `<Relationship Id="rId1" Type="${REL}/printerSettings" Target="../printerSettings/printerSettings${i + 1}.bin"/></Relationships>`,
      );
    }
  });

  const names = spec.definedNames?.length
    ? `<definedNames>${spec.definedNames
        .map((d) => `<definedName name="${d.name}"${d.localSheetId !== undefined ? ` localSheetId="${d.localSheetId}"` : ''}>${d.value}</definedName>`)
        .join('')}</definedNames>`
    : '';
  files['xl/workbook.xml'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook xmlns="${NS_MAIN}" xmlns:r="${NS_R}"><bookViews><workbookView/></bookViews>` +
      `<sheets>${sheetEls.join('')}</sheets>${names}<calcPr calcId="191029"/></workbook>`,
  );
  files['xl/_rels/workbook.xml.rels'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${wbRels.join('')}</Relationships>`,
  );
  files['_rels/.rels'] = strToU8(
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${rootRels.join('')}</Relationships>`,
  );
  const defaults =
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    (spec.macro ? '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>' : '') +
    (spec.thumbnail ? '<Default Extension="jpeg" ContentType="image/jpeg"/>' : '');
  const ct =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">${defaults}${overrides.join('')}</Types>`;

  // [Content_Types].xml first, as Excel writes it.
  return zipSync({ '[Content_Types].xml': strToU8(ct), ...files }, { level: 6 });
}

export interface TempDir {
  path: string;
  file(name: string, data?: Uint8Array): string;
  cleanup(): void;
}

export function tempDir(): TempDir {
  const path = mkdtempSync(join(tmpdir(), 'debloat-test-'));
  return {
    path,
    file(name, data) {
      const p = join(path, name);
      if (data) writeFileSync(p, data);
      return p;
    },
    cleanup() {
      rmSync(path, { recursive: true, force: true });
    },
  };
}

export function readZip(data: Uint8Array): Record<string, Uint8Array> {
  return unzipSync(data);
}

export function zipText(files: Record<string, Uint8Array>, name: string): string {
  const f = files[name];
  if (!f) throw new Error(`missing ${name}`);
  return strFromU8(f);
}
