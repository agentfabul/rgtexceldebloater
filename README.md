# Excel Debloater

Shrinks bloated `.xlsx` / `.xlsm` workbooks by removing redundant structure (millions of
empty formatted rows and cells, stale caches, oversized ranges) while keeping every
value, formula and format. Every output is verified before it is released: if a
single valued cell differs, the output is deleted and the job fails.

> **Status:** Phase 4 of 4 (core engine, CLI, REST API, web UI, Windows desktop app).
> Phase 4 ships a desktop app distributed through GitHub Releases instead of a Supabase
> deployment: workbooks never leave the user's computer.

## Desktop app (for users)

1. Open the project's **Releases** page
   (`https://github.com/agentfabul/rgtexceldebloater/releases/latest`) and download
   `Excel-Debloater-Setup-<version>.exe`.
2. Run it. It installs for the current user only (no administrator rights) and adds Start menu and
   desktop shortcuts.
   - The installer is not code-signed, so Windows may show **"Windows protected your PC"**.
     Click **More info → Run anyway**.
3. Open **Excel Debloater**, drop a workbook on the window, review the analysis, press **Debloat**,
   then **Save copy**.

What users should know:

- **Files stay on the computer.** The app runs its own processing on `127.0.0.1`, and only its
  own window can use it. Your original file is never changed; you save a new copy.
- **Temporary copies** live in `%TEMP%\excel-debloater-desktop`. They are deleted 30 minutes after
  processing, or when the app closes.
- **History and rule choices** are kept in the app's own storage under
  `%APPDATA%\Excel Debloater` (file names and sizes only, never contents).
- **Uninstall** from Windows Settings → Apps.
- Excel does not need to be installed.

## Quick start (developers)

Requires **Node.js 20.15+** (developed on Node 24).

### Desktop app

```powershell
npm install
npm run desktop      # build, then run the app in development
npm run dist:win     # build the installer: release\Excel-Debloater-Setup-<version>.exe
```

### Web app

```powershell
npm install
npm run build
npm start
```

Open **http://127.0.0.1:3000** in your browser and drop a workbook on the page:

1. **Analysis.** See why the file is big before anything changes: declared rows vs rows
   with data per sheet, and the largest parts of the file.
2. **Clean-ups.** Choose which rules to apply (your choice is remembered), then press **Debloat**.
3. **Result.** Size before and after, what was removed per sheet, the
   "Verified: all values and formulas identical" badge, and the download.
4. **History.** Earlier files stay listed in this browser (localStorage, metadata only) until you
   clear them. Downloads work until the server deletes the files (30 minutes after processing).

Press Ctrl+C in the terminal to stop; temp files are deleted.

### Command line

```powershell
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

## REST API

```powershell
npm run build
npm start
```

The API listens on http://127.0.0.1:3000. Try it with curl:

```powershell
curl.exe -F "file=@C:\path\to\bloated.xlsx" http://127.0.0.1:3000/api/jobs     # -> {"jobId":"..."}
curl.exe http://127.0.0.1:3000/api/jobs/<jobId>                                # poll until status = analyzed
curl.exe http://127.0.0.1:3000/api/jobs/<jobId>/analysis
curl.exe -X POST -H "Content-Type: application/json" -d "{}" http://127.0.0.1:3000/api/jobs/<jobId>/debloat
curl.exe http://127.0.0.1:3000/api/jobs/<jobId>                                # poll until status = done
curl.exe -OJ http://127.0.0.1:3000/api/jobs/<jobId>/download                   # saves <name>_debloated.xlsx
curl.exe -X DELETE http://127.0.0.1:3000/api/jobs/<jobId>
```

| Method | Path | Result |
|---|---|---|
| `POST` | `/api/jobs` | multipart field `file` -> `202 { jobId }`; analysis starts |
| `GET` | `/api/jobs/:id` | `{ status, stage, progress, error?, result? }` |
| `GET` | `/api/jobs/:id/analysis` | per-sheet declared vs real rows, empty cells, largest parts, ranges at risk |
| `POST` | `/api/jobs/:id/debloat` | `{ rules?: { "CALC_CHAIN": false, ... } }` -> `202`; omitted rules use their defaults |
| `GET` | `/api/jobs/:id/download` | the verified output (`409` until `done`) |
| `DELETE` | `/api/jobs/:id` | cancels running work, deletes all files -> `204` |
| `GET` | `/api/rules`, `/health` | rule metadata for the UI toggles; liveness check |

Status flow: `queued -> analyzing -> analyzed`, then after `POST /debloat`:
`queued -> processing -> verifying -> done`. Any step can end in `failed`. Errors always look like
`{ "error": { "code": "...", "message": "..." } }`. The full contract is in [openapi.yaml](openapi.yaml).

- Each task runs in its own child process (`src/server/jobs/worker.ts`), so the API stays responsive,
  an out-of-memory crash fails only that job, and a cancel releases every file handle.
- Uploads stream straight to disk under generated names. The file signature (zip / encrypted /
  legacy .xls) is checked before a job is created.
- Finished jobs and their files are deleted after `JOB_TTL_MINUTES`. Folders left by a crash are
  removed on startup, and Ctrl+C deletes all temp files.
- Storage sits behind `JobRepository` and `FileStore` (`src/server/persistence/`). Phase 2 uses
  memory and a temp folder; Phase 4 swaps in Supabase.

| Variable | Default | Meaning |
|---|---|---|
| `HOST` / `PORT` | `127.0.0.1` / `3000` | Listen address. Local only by default: there is no login until Phase 4 |
| `MAX_UPLOAD_MB` | `500` | Upload limit |
| `JOB_TTL_MINUTES` | `30` | Delete a job this long after it finishes |
| `JOB_TIMEOUT_MINUTES` | `15` | Stop a task that runs longer |
| `MAX_CONCURRENT_JOBS` | `2` | Tasks processed at once; the rest queue |
| `MAX_JOBS` | `50` | Jobs kept at once; further uploads get `503` |
| `WORKER_MAX_MEMORY_MB` | `1024` | Heap limit of each processing child |
| `DATA_DIR` | `%TEMP%\excel-debloater` | Where uploads and outputs are kept |

## Tests and benchmark

```powershell
npm test
```

```powershell
npm run typecheck
```

```powershell
npm run test:e2e
```

```powershell
npm run bench
```

`npm test` first builds `dist/` (the API tests run the compiled worker), then runs 106 Vitest tests:

- **API (38 tests).** The full upload-to-download flow with a real child process; rejected
  uploads, limits and validation; queueing, expiry, cancel and timeout; the verification gate;
  serving the UI; the desktop access guard (secret cookie, Host check); port fallback.
- **UI logic (16 tests).** Formatting, file pre-checks, part names, desktop/web wording, and history
  and settings storage (including corrupted or full storage).

`npm run test:e2e` (8 tests) drives real apps:

- **Web (6 tests).** The installed **Microsoft Edge** (headless, no browser download; set
  `E2E_BROWSER_CHANNEL=chrome` for Chrome) runs upload → analysis → rule toggle → verified result
  → download (valued cells compared with the original) → history surviving a reload → remembered
  rules → clear history. It also covers rejected and corrupt files, an expired job link, keyboard
  access, and a 360 px phone width.
- **Desktop (2 tests).** The Electron app debloats, saves the copy (cells compared again), refuses
  outside requests (403), deletes temp files on quit, and keeps the history across restarts.
  Set `E2E_DESKTOP_EXE="release\win-unpacked\Excel Debloater.exe"` to run them against the
  packaged app; the release workflow does this.

The engine tests use small generated fixtures: trailing rows to row 1,048,576,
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
src/desktop/main.ts    Electron main process: local server + locked-down window, Save dialog
src/server/
  index.ts             starts the web app and API (npm start)
  start.ts             startServer(), shared by npm start and the desktop app
  http/                Express app, routes, error mapping, streaming upload, static UI,
                       access.ts (desktop: per-launch secret cookie + Host check)
  jobs/                JobService (queue, lifecycle, cleanup), child-process executor + worker
  persistence/         JobRepository / FileStore interfaces, memory + temp-folder versions
src/shared/apiTypes.ts the HTTP contract, shared by server and browser
src/web/               browser UI in TypeScript (no framework), compiled to dist/browser
  main.ts              screen flow; the current job lives in the URL (#/jobs/<id>)
  views.ts             render functions (textContent only, never innerHTML)
  api.ts               typed API client (XHR upload for progress)
  storage.ts           HistoryStore / SettingsStore interfaces + localStorage versions
  describe.ts, format.ts, wording.ts  pure display logic (unit-tested)
web/                   index.html, styles.css (light and dark), favicon
build/icon.png         app icon (electron-builder makes the .ico)
test/                  Vitest suites, fixture builders, independent oracle; test/e2e: browser + desktop
bench/                 large-fixture generator and benchmark
.github/workflows/     ci.yml (tests on every push), release.yml (installer on version tags)
```

## Releasing a new desktop version

```powershell
npm version patch          # or minor / major: bumps package.json, commits, tags vX.Y.Z
git push --follow-tags
```

The **Release desktop app** workflow (`.github/workflows/release.yml`) runs on the tag, on a
Windows runner. It checks the tag matches `package.json`, runs all tests, builds the installer,
tests the packaged app, and creates a **draft** GitHub release with
`Excel-Debloater-Setup-<version>.exe` attached. Open the draft on GitHub, check it, and press
**Publish**. Then share the link: `https://github.com/agentfabul/rgtexceldebloater/releases/latest`.

- **Private repository:** only people with access to the repo can download its releases. To share
  with everyone while keeping the code private, publish the installers in a separate public repo.
- **Code signing (optional):** set up a certificate (or Azure Trusted Signing) and electron-builder's
  `win.signtoolOptions` / `CSC_LINK` secrets to remove the "Windows protected your PC" warning.
- **Rollback:** unpublish (or mark as pre-release) the bad release; the previous one becomes
  "latest" again.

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
