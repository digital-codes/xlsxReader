# Tasks

## 1. Borrow datencafe's test harness (plain jsdom vitest)

- [x] 1.1 `xlsxReader/vitest.config.ts`: drop the `browser` block (webdriverio
  provider + firefox instance) and keep `environment: 'jsdom'`, `globals: true`,
  `assetsInclude: ['**/*.xlsx']` — verify with `npx vitest run` that all 6
  existing tests pass without geckodriver
- [x] 1.2 `xlsxReader/package.json`: set `test` script to `vitest run` and
  `test:watch` to `vitest` (datencafe scripts) and remove the now-dead
  `@vitest/browser` + `@vitest/browser-webdriverio` devDependencies; verify the
  removed packages are absent from both `package.json` and `package-lock.json`
  after lockfile refresh (`npm ls @vitest/browser` empty)

## 2. Empty-row/column fixtures and regression tests

- [x] 2.1 `xlsxReader/test/generate-fixtures.mjs`: add fixture sheets — trailing
  styled empty `<row>`s, interleaved valueless rows, empty first row with the
  real header further down, styled-only header cells beyond data, short header
  vs wide data rows, whitespace-only cells, an entirely empty sheet — and run
  `node test/generate-fixtures.mjs` to (re)generate `assets/*.xlsx`; verify the
  new files exist and old fixture files are byte-identical in behaviour
- [x] 2.2 `xlsxReader/test/xlsxReader.test.ts`: add a describe block per spec
  scenario group (empty-row culling incl. header promotion, empty-column
  culling incl. empty-header-with-data, column span from non-empty cells,
  whitespace-only cells, all-empty sheet → `[]`) and confirm the historical
  sheet-resolution tests still pass; verify with `npx vitest run`

## 3. Parser implementation (empty-row/column culling)

- [x] 3.1 `xlsxReader/src/XlsxReader.ts` (`parseSheetData` + call site): implement
  the design-D2 pass — empty-cell definition (`null`/`""`/whitespace-only),
  drop valueless rows including leading ones, column span = widest non-empty
  column across all rows, drop fully-empty columns, all-empty sheet → `[]` —
  keeping the exported API (`getWorksheetNames`, `readWorksheetByName`)
  unchanged; verify the full suite is green (`npx vitest run`)
- [x] 3.2 `xlsxReader/src/XlsxReader.ts`: keep resolution behaviour (relationships
  + legacy fallback) untouched and re-run the "Sheet resolution via package
  relationships" block as its own check (`npx vitest run -t "Sheet resolution"`)

## 4. Dependency removal (tensorflow)

- [x] 4.1 `xlsxReader/package.json` + `package-lock.json`: remove the
  `@tensorflow/tfjs-node` devDependency and refresh the lockfile (`npm
  install`); verify `npm ls @tensorflow/tfjs-node` errors with "(empty)" and no
  `@tensorflow/*` entry remains in `package-lock.json`
- [x] 4.2 Whole-repo grep check (`src/`, `test/`, config files): no
  `tensorflow`/`tfjs` import or reference remains; verify with
  `grep -ri tensorflow --include="*.ts" --include="*.json" -l src test
  package.json` returning only intentional matches (none in code)

## 5. Release preparation and integration verification

- [x] 5.1 `xlsxReader/package.json`: bump `version` to `0.2.0`; verify
  `npm run build` (tsc) succeeds and `npm test` (=`vitest run`) is fully green
- [x] 5.2 `xlsxReader/docs/`: regenerate typedoc (`npm run doc`) so the docs
  match the unchanged public API; verify the generated file set updates cleanly
- [x] 5.3 Integration sanity (read-only consumer check): confirm against
  datencafe's `src/classes/LoadExcel.ts` (`/mnt_ai/agent/datencafe`) that the
  new output shape is compatible — its padding/coercion loop and empty-row
  report tolerate the compact tables; verify with a throwaway node script in
  `/tmp/opencode` that feeds a culled fixture table through the same
  padding/coercion steps (no datencafe edits)

## Workflow follow-up

- Owner (user) pushes/publishes: tag `v0.2.0` on
  `github.com/digital-codes/xlsxReader` (no automated publishing in this change).
- datencafe (separate OpenSpec change in `/mnt_ai/agent/datencafe`): bump the
  `xlsxreader` pin from `semver:~0.1.0` to `~0.2.0`, re-verify the
  RegioMovePort POI 2023 export loads compactly, and optionally retire the
  now-never-firing `dropEmpty` toggle.
- Jest housekeeping (separate change): remove `jest`, `ts-jest`,
  `jest-environment-jsdom`, `@types/jest` and the `jest` config block once
  fully unreferenced.
