# Proposal

## Why

Two independent defects in the in-house `xlsxreader` package (consumed by datencafe's
Excel load node):

1. **Ghost TensorFlow dependency.** `@tensorflow/tfjs-node@^4.22.0` sits in
   `devDependencies` but is imported nowhere in `src/` or `test/` — it drags the whole
   tfjs dependency chain (incl. vulnerable transitive deps such as `tar`,
   `@mapbox/node-pre-gyp`, `adm-zip`; see the datencafe split-06 phase notes) into every
   dev install of a library whose stated identity is "dependency-light .xlsx parser
   (jszip only)". The in-house `dfLib` package is **not** a replacement here: xlsxReader
   parses sheets into plain arrays and performs no DataFrame/tensor work, so after
   removing tfjs the parser needs no new dependency at all.
2. **Padded-out tables.** `parseSheetData` reproduces every `<row>` element in document
   order and clips data columns to the header row's cell count. Real-world exports
   (e.g. the RegioMovePort POI 2023 open-data file: 9351 of 9447 parsed rows empty)
   carry thousands of styled-but-valueless rows, and a wide styled header yields
   all-empty columns — consumers then receive enormously large, useless tables. The
   only mitigation today lives in the consumer (datencafe `LoadExcel` opt-in
   `dropEmpty` toggle); the library itself should never emit them.

## What Changes

- Remove the unused `@tensorflow/tfjs-node` devDependency (and its lockfile entries);
  no replacement dependency is added — the parser stays `jszip` + `axios` only.
- **BREAKING** `readWorksheetByName` returns tables that contain no fully-empty rows
  and no fully-empty columns: a row/column is kept only if it has at least one
  non-empty cell (empty = `null`, `""`, or whitespace-only); empty *cells* are kept
  as `null` inside kept rows/columns.
- Empty leading rows are culled as well, so the header row becomes the first
  non-empty row of the sheet (previously an empty first row collapsed the whole
  output to `[[], ...]` via the zero-column clamp).
- The column span is derived from the cells that carry non-empty values anywhere in
  the sheet instead of the header row's cell count: data columns to the right of a
  short header survive (currently silently dropped), while styled-but-valueless
  cells no longer manufacture ghost columns.
- Regression fixtures + tests for: trailing/interleaved empty rows, fully-empty
  columns, empty first row, short header vs wide data, all-empty sheet.
- **Borrow datencafe's test framework**: replace the browser-mode vitest harness
  (`browser.enabled` + webdriverio/firefox provider, requires geckodriver) with
  datencafe's plain jsdom vitest setup — drop the `browser` block from
  `vitest.config.ts`, pin `test` to `vitest run` and `test:watch` to `vitest`, and
  remove the then-dead `@vitest/browser` + `@vitest/browser-webdriverio`
  devDependencies. Verified during planning: `--browser.enabled=false` runs all 6
  existing tests green in <1 s under plain jsdom (Node 22 DOM globals +
  `environment: 'jsdom'`).
- Version bump `0.1.1` → `0.2.0` for the output-shape change (owner pushes tag
  `v0.2.0`).

Out of scope (recorded so the boundary is explicit):

- No dtype/number-date coercion (stays in the consumer, per the v0.1.1 change).
- No change to sheet-part resolution (relationships-based since v0.1.1), shared/
  inline-string parsing, formula-cell handling, or `getWorksheetNames`.
- No changes to datencafe code: after its pin bump the `LoadExcel` `dropEmpty`
  toggle simply turns into a never-firing safeguard (empty-row warning clears on
  zero empty rows); removing/retiring that toggle belongs to a datencafe change.
- No removal of the unused Jest leftovers (`jest`, `ts-jest`, `jest-environment-jsdom`,
  `@types/jest`, the `jest` config block) — once `test:watch` moves to vitest they are
  fully unreferenced, but their removal belongs to a separate housekeeping change.
- No legacy binary `.xls`, streaming/huge-file performance work, or calendar/date
  support; the parser stays jszip + DOMParser.

## Capabilities

### New Capabilities

- `worksheet-parsing`: the contract for turning a worksheet package part into a
  table — sheet-part resolution input, header-first array-of-arrays output, and the
  guarantee that returned tables contain no fully-empty rows or columns.

### Modified Capabilities

(none — the project has no main specs yet; `worksheet-parsing` is introduced fresh)

## Impact

- `src/XlsxReader.ts`: row/column culling + column-span logic in `parseSheetData`
  (and its call site); no exported signature changes — `getWorksheetNames` and
  `readWorksheetByName` keep name, parameters and promise type.
- `package.json` / `package-lock.json`: `@tensorflow/tfjs-node` removed; version
  `0.2.0`.
- `vitest.config.ts` moved to a plain-jsdom vitest setup (no browser provider);
  `test/` regains a runnable suite in plain environments (no geckodriver), which is
  what makes the new regression tests verifiable in CI and during apply.
- `test/generate-fixtures.mjs` + `test/xlsxReader.test.ts` + `assets/`: new
  empty-row/column fixtures and assertions; existing fixtures keep passing (their
  rows all carry values).
- Consumers (datencafe): API-compatible; parsed payload shrinks (empty padding
  gone, short-header data loss fixed). Wire format remains an array of arrays with
  row 0 as header, so no datencafe code edit is required.
- Bundle/dev-install footprint: tfjs-node chain (~hundreds of MB incl. native
  binaries) leaves dev installs and Dependabot noise.
