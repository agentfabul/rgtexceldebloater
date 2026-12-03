# Excel Debloater

Shrinks bloated `.xlsx` / `.xlsm` workbooks by removing redundant structure (millions of
empty formatted rows and cells, stale caches, oversized ranges) while keeping every
value, formula and format. Every output is verified before it is released: if a
single valued cell differs, the output is deleted and the job fails.

> **Status:** Phase 1 of 4 (core engine + CLI). The REST API, web UI and Supabase
> deployment come in later phases.

## Quick start

Requires **Node.js 20.15+** (developed on Node 24).

```powershell
npm install
npm run build
npx debloat "C:\path\to\bloated.xlsx" "C:\path\to\bloated_debloated.xlsx"
```

Look before you change anything (read-only):

```powershell
npx debloat --analyze "C:\path\to\bloated.xlsx"
```

Example output on a 28 MB workbook with two sheets declaring 1,048,576 rows:

```
Before: 27.85 MB   After: 43.8 KB   Saved: 99.85%
  Sheet2   rows -1047990  cells -4191960  spans -586  dimension A1:XFD1048576 -> A1:H586
  Sheet5   rows -1048458  cells -4193832  spans -118  dimension A1:XFD1048576 -> A1:H118
  calcChain.xml removed
Verified: all values and formulas identical (6432 cells in 10 sheets, 12 parts byte-identical).
```

### CLI options

| Flag | Effect |
|---|---|
| `--analyze` | Analyse only: declared vs real rows, empty cells, largest parts, ranges at risk |
| `--json` | Print the full report as JSON |
| `--force` | Overwrite an existing output file |
| `--no-trailing-rows` | Keep rows below the last data row |
| `--no-styled-cells` | Keep empty styled cells right of the data |
| `--no-spans` | Keep row `spans` attributes |
| `--no-dimension` | Keep the declared `<dimension>` |
| `--no-ranges` | Keep conditional-format / validation ranges as they are |
| `--no-calc-chain` | Keep `xl/calcChain.xml` |
| `--metadata` | **Off by default.** Remove thumbnail, unreferenced printer settings, unused named cell styles |

Exit codes: `0` success, `1` error (corrupt, unsupported, password-protected), `2` usage error, `3` integrity check failed.

## Tests and benchmark

```powershell
npm test
```

```powershell
npm run typecheck
```

```powershell
npm run bench
```

`npm test` runs 52 Vitest tests on small generated fixtures: trailing rows to row 1,048,576,
styled cells out to column XFD, stale calcChain, far-reaching conditional formats,
a workbook with nothing to remove, `.xlsm` macros, corrupt / truncated / encrypted /
legacy files, hidden rows, defined names, metadata. The property-style tests check that the set of
valued cells is identical before and after, for every fixture and for 200 seeded random
workbooks with random rule toggles. They use an independent regex-based extractor that
shares no code with the engine.

`npm run bench` generates (once) `bench/out/large.xlsx`, a 10-sheet workbook shaped like
the real 28 MB example, and debloats it in a fresh process. Reference result on a laptop:

| Metric | Result | Target |
|---|---|---|
| Input | 27.85 MB zip, **302 MB** sheet XML, 8.4M empty styled cells | 200 MB XML |
| Output | 0.043 MB (**99.85 %** smaller) | > 95 % |
| Duration | **19.1 s** | < 60 s |
| Peak RSS | **114 MB** | < 500 MB |
| Verification | 6,432 valued cells identical | identical |

## How it works

An `.xlsx` is a zip of XML parts. The engine never loads a workbook into an object model:

```
input.xlsx ─► ZipReader (yauzl, CRC-checked streams)
               │
               ├─ 1. Analyse   each worksheet streamed through saxes (real XML parser):
               │               last data row/column, empty cells, digests of all valued cells
               ├─ 2. Plan      per-sheet limits from the rules (pure function)
               ├─ 3. Write     worksheets: byte-faithful streaming scanner (copies text
               │               verbatim, applies only planned edits); other parts copied;
               │               everything re-deflated at level 9 by ZipWriter
               └─ 4. Verify    re-open the output and prove: valued-cell digests equal,
                               sheet structure outside sheetData equal, untouched parts
                               byte-identical (SHA-256), package still valid
```

Two different parsers are deliberate: the transform uses a fast hand-written scanner and the
verification uses saxes, so a bug in one cannot hide itself.

```
src/engine/
  debloat.ts           orchestration: analyzeWorkbook(), debloatWorkbook()
  rules.ts             the 7 toggleable rules and their defaults
  sheet/analyze.ts     saxes-based analysis + digests (also used for verification)
  sheet/plan.ts        rule options -> per-sheet limits and new dimension
  sheet/transform.ts   streaming byte-faithful worksheet rewriter
  parts/               calcChain / metadata / named-style edits on small parts
  opc/package.ts       content types, relationships, workbook sheet list
  verify.ts            integrity verification (gates the output)
  zip/                 reader (yauzl), writer (DEFLATE 9), UTF-8 streaming
src/cli/debloat.ts     command-line tool
test/                  Vitest suites, fixture builders, independent oracle
bench/                 large-fixture generator and benchmark
```

## Rules

| Rule | Default | What it does |
|---|---|---|
| `TRAILING_EMPTY_ROWS` | on | Removes rows after the last row with a value, formula or inline string. Blank rows inside the data are never removed. |
| `EMPTY_STYLED_CELLS` | on | Removes empty cells more than 2 columns right of the last data column. Empty styled cells inside the used area are kept. |
| `ROW_SPANS` | on | Removes the optional `spans` hint from rows. |
| `DIMENSION` | on | Rewrites `<dimension ref>` to the range of the remaining cells. |
| `RANGE_TRIMMING` | on | Shrinks CF / data-validation `sqref` ranges (including x14 `xm:sqref`) to the used range. Rules are kept. |
| `CALC_CHAIN` | on | Removes `xl/calcChain.xml` plus its content type and relationship. Excel rebuilds it. |
| `METADATA` | **off** | Removes the thumbnail, unreferenced printer settings and unused named cell styles. |

Never modified: cell values, formulas, shared strings, defined names, merged cells,
autofilters, column widths, external links, drawings, charts, pivot tables, comments,
macros (`vbaProject.bin`).

## Design decisions and assumptions

- **Range trimming only moves the bottom-right corner.** Relative references in CF and validation formulas are anchored to the top-left cell, so anchors are never moved and ranges are never dropped. A range that starts outside the used area is left as it is.
- **Hidden rows stay hidden.** A hidden row below the data is kept as an empty `<row hidden="1"/>` (its empty cells are removed), unless the sheet already hides unused rows by default (`zeroHeight`).
- **"Data" is conservative.** Any cell with any child content (`<v>`, `<f>`, `<is>`, even an empty `<v/>`) counts as data, and so does any non-cell content in a row. A sheet with no data at all loses all its rows (as the spec's rule implies).
- **Ranges at risk are reported, never changed.** These are defined names, print areas and autofilters that reach past the trimmed area. Whole-column or whole-row references (`$A:$A`) are intentional and not reported.
- **Unused styles:** only *named* cell styles (`cellStyles`) no cell format uses are removed, with their `cellStyleXfs`. Cell formats (`cellXfs`) are never removed, so every `s=` index in every sheet stays valid.
- **Recompression:** every part is re-deflated at level 9. "Untouched" parts are byte-identical after decompression, which the verification proves with SHA-256.
- **Output extension:** keep the input's extension (`.xlsm` stays `.xlsm`). Excel refuses to open macro content saved as `.xlsx`.
- **Limits:** no zip64 on output, so outputs over 4 GB or 65,535 entries are rejected with `LIMIT_EXCEEDED`. Parts must be UTF-8, which Excel always writes. Chartsheets and macro sheets are copied untouched.

## Programmatic use

```ts
import { analyzeWorkbook, debloatWorkbook } from './dist/engine/index.js';

const analysis = await analyzeWorkbook('in.xlsx');
const result = await debloatWorkbook('in.xlsx', 'out.xlsx', { METADATA: false }, {
  onProgress: (e) => console.log(e.phase, Math.round(e.overall * 100)),
});
// result.verification.passed === true, or an IntegrityError was thrown and out.xlsx deleted
```

Errors carry a stable `code`: `UNSUPPORTED_FORMAT`, `PASSWORD_PROTECTED`, `CORRUPT_FILE`,
`INTEGRITY_FAILED`, `LIMIT_EXCEEDED`.
