import { ZipWriter, dosTimestampNow, type EntrySink } from '../src/engine/zip/writer.js';

const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MAX_ROW = 1_048_576;

export interface LargeFixtureStats {
  sheetXmlBytes: number;
  emptyCells: number;
}

function col(n: number): string {
  let s = '';
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s;
  return s;
}

async function writeBloatedSheet(sink: EntrySink, lastDataRow: number, stats: LargeFixtureStats, maxRow: number): Promise<void> {
  let batch = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet ${NS}><dimension ref="A1:XFD${maxRow}"/>` +
    '<sheetViews><sheetView workbookViewId="0"/></sheetViews><sheetFormatPr defaultRowHeight="15"/>' +
    `<cols><col min="1" max="16384" width="9" style="1"/></cols><sheetData>`;
  const flush = async (force = false): Promise<void> => {
    if (batch.length > 1 << 20 || force) {
      stats.sheetXmlBytes += Buffer.byteLength(batch);
      await sink.write(batch);
      batch = '';
    }
  };
  for (let r = 1; r <= maxRow; r++) {
    if (r <= lastDataRow) {
      batch += `<row r="${r}" spans="1:8">`;
      for (let c = 1; c <= 8; c++) {
        const ref = `${col(c)}${r}`;
        if (c === 1) batch += `<c r="${ref}" t="s"><v>${r % 3}</v></c>`;
        else if (c === 4 && r > 1) batch += `<c r="${ref}" s="1"><f>B${r}*C${r}</f><v>${r * 2}</v></c>`;
        else batch += `<c r="${ref}" s="1"><v>${(r * c) / 7}</v></c>`;
      }
      batch += '</row>';
    } else {
      // Empty formatted cells reaching column XFD, the classic bloat pattern.
      batch += `<row r="${r}" spans="1:16384" s="1" customFormat="1"><c r="A${r}" s="1"/><c r="B${r}" s="1"/><c r="C${r}" s="1"/><c r="XFD${r}" s="1"/></row>`;
      stats.emptyCells += 4;
    }
    await flush();
  }
  batch += '</sheetData><pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';
  await flush(true);
}

function smallSheet(i: number): string {
  let rows = '';
  for (let r = 1; r <= 50; r++) rows += `<row r="${r}"><c r="A${r}"><v>${r * i}</v></c><c r="B${r}" t="s"><v>0</v></c></row>`;
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet ${NS}><dimension ref="A1:B50"/><sheetData>${rows}</sheetData></worksheet>`;
}

/**
 * Writes a workbook shaped like the real-world example: 10 sheets, of which sheets 2
 * and 5 declare 1,048,576 rows with data ending at rows 586 and 118 and millions of
 * empty styled cells out to column XFD.
 */
export async function generateLargeFixture(path: string, maxRow = MAX_ROW): Promise<LargeFixtureStats> {
  const stats: LargeFixtureStats = { sheetXmlBytes: 0, emptyCells: 0 };
  const meta = dosTimestampNow();
  const zip = ZipWriter.create(path);
  const sheetCount = 10;
  const ct =
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    Array.from({ length: sheetCount }, (_, i) => `<Override PartName="/xl/worksheets/sheet${i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>`).join('') +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>' +
    '<Override PartName="/xl/calcChain.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"/></Types>';
  await zip.addBuffer('[Content_Types].xml', meta, ct);
  await zip.addBuffer('_rels/.rels', meta,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>`);
  await zip.addBuffer('xl/workbook.xml', meta,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<workbook ${NS}><sheets>` +
      Array.from({ length: sheetCount }, (_, i) => `<sheet name="Sheet${i + 1}" sheetId="${i + 1}" r:id="rId${i + 1}"/>`).join('') +
      '</sheets><definedNames><definedName name="_xlnm.Print_Area" localSheetId="1">Sheet2!$A$1:$H$586</definedName></definedNames></workbook>');
  await zip.addBuffer('xl/_rels/workbook.xml.rels', meta,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">` +
      Array.from({ length: sheetCount }, (_, i) => `<Relationship Id="rId${i + 1}" Type="${REL}/worksheet" Target="worksheets/sheet${i + 1}.xml"/>`).join('') +
      `<Relationship Id="rId20" Type="${REL}/styles" Target="styles.xml"/><Relationship Id="rId21" Type="${REL}/sharedStrings" Target="sharedStrings.xml"/>` +
      `<Relationship Id="rId22" Type="${REL}/calcChain" Target="calcChain.xml"/></Relationships>`);
  await zip.addBuffer('xl/styles.xml', meta,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/></font></fonts>` +
      '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="2"><border/><border><left style="thin"/></border></borders>' +
      '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="2"><xf xfId="0"/><xf borderId="1" xfId="0" applyBorder="1"/></cellXfs>' +
      '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>');
  await zip.addBuffer('xl/sharedStrings.xml', meta,
    `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" count="3" uniqueCount="3"><si><t>alpha</t></si><si><t>beta</t></si><si><t>gamma</t></si></sst>`);
  for (let i = 1; i <= sheetCount; i++) {
    if (i === 2 || i === 5) {
      await zip.addEntry(`xl/worksheets/sheet${i}.xml`, meta, (sink) => writeBloatedSheet(sink, i === 2 ? 586 : 118, stats, maxRow));
    } else {
      await zip.addBuffer(`xl/worksheets/sheet${i}.xml`, meta, smallSheet(i));
    }
  }
  await zip.addBuffer('xl/calcChain.xml', meta,
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<calcChain xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><c r="D2" i="2"/></calcChain>');
  zip.finish();
  return stats;
}
