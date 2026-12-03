import { buildXlsx, cell, row, sheetXml, DEFAULT_STYLES, type WorkbookSpec } from './helpers/xlsx.js';

/** Data block: `rows` rows x `cols` columns of numbers/strings/formulas from row 1. */
export function dataRows(rows: number, cols: number, extraAttrs = 'spans="1:16384"'): string[] {
  const out: string[] = [];
  for (let r = 1; r <= rows; r++) {
    const cells: string[] = [];
    for (let c = 0; c < cols; c++) {
      const ref = `${String.fromCharCode(65 + c)}${r}`;
      if (c === 0) cells.push(cell({ ref, v: String(r) }));
      else if (c === 1) cells.push(cell({ ref, t: 's', v: '0' }));
      else if (c === 2 && r > 1) cells.push(cell({ ref, f: `A${r}*2`, v: String(r * 2) }));
      else cells.push(cell({ ref, s: 1, v: `${r}.${c}` }));
    }
    out.push(row(r, cells, extraAttrs));
  }
  return out;
}

/** Trailing styled rows, each with empty styled cells reaching column XFD. */
export function bloatRows(from: number, to: number, step = 1, cellsPerRow = ['A', 'B', 'XFD']): string[] {
  const out: string[] = [];
  for (let r = from; r <= to; r += step) {
    out.push(row(r, cellsPerRow.map((col) => cell({ ref: `${col}${r}`, s: 1 })), 'spans="1:16384" s="1" customFormat="1"'));
  }
  if ((to - from) % step !== 0) out.push(row(to, [cell({ ref: `A${to}`, s: 1 })], 's="1" customFormat="1"'));
  return out;
}

export const fixtures: Record<string, () => WorkbookSpec> = {
  trailingRowsToMax: () => ({
    sharedStrings: ['hello'],
    sheets: [
      {
        name: 'Data',
        xml: sheetXml({ dimension: 'A1:XFD1048576', rows: [...dataRows(20, 4), ...bloatRows(21, 1_048_576, 4096)].join('') }),
      },
    ],
  }),
  styledCellsToXfd: () => ({
    sharedStrings: ['hello'],
    sheets: [
      {
        name: 'Wide',
        xml: sheetXml({
          dimension: 'A1:XFD10',
          rows: Array.from({ length: 10 }, (_, i) =>
            row(i + 1, [
              cell({ ref: `A${i + 1}`, v: String(i) }),
              cell({ ref: `C${i + 1}`, s: 1 }),
              cell({ ref: `E${i + 1}`, s: 1 }),
              cell({ ref: `F${i + 1}`, s: 1 }),
              cell({ ref: `AA${i + 1}`, s: 1 }),
              cell({ ref: `XFD${i + 1}`, s: 1 }),
            ], 'spans="1:16384"'),
          ).join(''),
        }),
      },
    ],
  }),
  staleCalcChain: () => ({
    calcChain: true,
    sharedStrings: ['hello'],
    sheets: [{ name: 'Calc', xml: sheetXml({ dimension: 'A1:C5', rows: dataRows(5, 3, '').join('') }) }],
  }),
  farConditionalFormats: () => ({
    sharedStrings: ['hello'],
    sheets: [
      {
        name: 'CF',
        xml: sheetXml({
          dimension: 'A1:D10',
          rows: dataRows(10, 4, '').join(''),
          after:
            '<conditionalFormatting sqref="A1:XFD1048576"><cfRule type="cellIs" dxfId="0" priority="1" operator="greaterThan"><formula>5</formula></cfRule></conditionalFormatting>' +
            '<conditionalFormatting sqref="B2:B1048576 H1:XFD50"><cfRule type="expression" dxfId="0" priority="2"><formula>$A2&gt;3</formula></cfRule></conditionalFormatting>' +
            '<dataValidations count="1"><dataValidation type="list" allowBlank="1" sqref="D1:D1048576"><formula1>"a,b"</formula1></dataValidation></dataValidations>',
          extLst:
            '<extLst><ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}"><x14:conditionalFormattings><x14:conditionalFormatting>' +
            '<x14:cfRule type="dataBar" id="{00000000-0000-0000-0000-000000000001}"><x14:dataBar minLength="0" maxLength="100">' +
            '<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FFFF0000"/><x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule>' +
            '<xm:sqref>C1:C1048576</xm:sqref></x14:conditionalFormatting></x14:conditionalFormattings></ext></extLst>',
        }),
      },
    ],
  }),
  nothingToRemove: () => ({
    sharedStrings: ['hello'],
    definedNames: [{ name: '_xlnm.Print_Area', localSheetId: 0, value: 'Clean!$A$1:$C$5' }],
    sheets: [{ name: 'Clean', xml: sheetXml({ dimension: 'A1:C5', rows: dataRows(5, 3, '').join('') }) }],
  }),
  macroWorkbook: () => ({
    macro: true,
    sharedStrings: ['hello'],
    sheets: [{ name: 'Macro', xml: sheetXml({ dimension: 'A1:XFD300', rows: [...dataRows(3, 3), ...bloatRows(4, 300)].join('') }) }],
  }),
  exampleShaped: () => {
    // Shaped like the real 28 MB example: 10 sheets, two of them declare 1,048,576 rows
    // with data ending at rows 586 and 118, the rest of the rows are empty styled cells.
    const sheets: WorkbookSpec['sheets'] = [];
    for (let i = 1; i <= 10; i++) {
      if (i === 2 || i === 5) {
        const last = i === 2 ? 586 : 118;
        sheets.push({
          name: `Sheet${i}`,
          xml: sheetXml({
            dimension: 'A1:XFD1048576',
            rows: [...dataRows(last, 6), ...bloatRows(last + 1, 1_048_576, 37, ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H', 'XFC', 'XFD'])].join(''),
          }),
        });
      } else {
        sheets.push({ name: `Sheet${i}`, xml: sheetXml({ dimension: 'A1:C20', rows: dataRows(20, 3, '').join('') }) });
      }
    }
    return { sheets, sharedStrings: ['hello'], calcChain: true };
  },
  hiddenAndNames: () => ({
    sharedStrings: ['hello'],
    definedNames: [
      { name: 'BigRange', value: "'Names Sheet'!$A$1:$C$5000" },
      { name: 'WholeCol', value: "'Names Sheet'!$A:$A" },
      { name: '_xlnm.Print_Area', localSheetId: 0, value: "'Names Sheet'!$A$1:$C$3" },
    ],
    sheets: [
      {
        name: 'Names Sheet',
        xml: sheetXml({
          dimension: 'A1:C5000',
          rows: [
            ...dataRows(3, 3),
            row(4, []),
            row(5, [cell({ ref: 'A5', v: '5' })]),
            row(6, [cell({ ref: 'A6', s: 1 })], 'hidden="1"'),
            row(7, [cell({ ref: 'A7', s: 1 })]),
            row(5000, [cell({ ref: 'A5000', s: 1 })], 'hidden="1" spans="1:3"'),
          ].join(''),
          after: '<autoFilter ref="A1:C5000"/><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells>',
        }),
      },
    ],
  }),
  metadataBloat: () => ({
    thumbnail: true,
    sharedStrings: ['hello'],
    printerSettings: [{ referencedBySheet: 1 }, {}],
    stylesXml: DEFAULT_STYLES.replace(
      /<cellStyleXfs count="1">.*?<\/cellStyleXfs>/,
      '<cellStyleXfs count="4"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/><xf numFmtId="0" fontId="0" fillId="1" borderId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1"/></cellStyleXfs>',
    )
      .replace(
        /<cellXfs count="2">.*?<\/cellXfs>/,
        '<cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/><xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="3" applyBorder="1"/></cellXfs>',
      )
      .replace(
        /<cellStyles count="1">.*?<\/cellStyles>/,
        '<cellStyles count="4"><cellStyle name="Junk 1" xfId="1"/><cellStyle name="Normal" xfId="0" builtinId="0"/><cellStyle name="Junk 2" xfId="2"/><cellStyle name="Used" xfId="3"/></cellStyles>',
      ),
    sheets: [{ name: 'Meta', xml: sheetXml({ dimension: 'A1:C5', rows: dataRows(5, 3, '').join('') }) }],
  }),
};

export function buildFixture(name: keyof typeof fixtures): Uint8Array {
  const f = fixtures[name];
  if (!f) throw new Error(`unknown fixture ${name}`);
  return buildXlsx(f());
}
