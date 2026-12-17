# Design

## Context

`xlsxreader` v0.1.1 is a jszip + DOMParser xlsx parser returning header-first
array-of-arrays tables (`readWorksheetByName`) with sheet-part resolution over
workbook relationships (v0.1.1 fix). Two grievances (see proposal.md — Why):
a fully unused `@tensorflow/tfjs-node` devDependency, and parsed tables padded
with fully-empty rows/columns; the consumer (datencafe `LoadExcel`) currently
mitigates with an opt-in `dropEmpty` toggle after hitting a 9351/9447-empty-rows
file. The vitest harness runs in browser mode (webdriverio + firefox) and
therefore needs geckodriver, which made it unrunnable in plain environments;
datencafe's own vitest setup (plain `environment: 'jsdom'`, `vitest run`) runs
everywhere and proved green here during planning (6/6 tests, `--browser.enabled=false`).

## Goals / Non-Goals

**Goals:**
- Never emit a fully-empty row or a fully-empty column from a parsed sheet;
  empty cells inside kept rows/columns stay as `null` (spec:
  `specs/worksheet-parsing/spec.md`).
- Derived cleanly from the sheet XML: first non-empty row becomes the header,
  column span follows non-empty cells rather than the header width.
- Leave the package jszip-only in spirit: tfjs goes out, no dfLib comes in.
- A test suite that runs in plain node/jsdom, using the datencafe harness shape.

**Non-Goals:**
- Row-position reconstruction from the `<row r>` attribute (see Decision D2).
- Dtypes/number-date coercion, formula evaluation, streaming/performance work
  (stay with the consumer, unchanged).
- Removing datencafe's `dropEmpty` toggle or any datencafe code.
- Jest tooling cleanup (follow-up housekeeping change).

## Decisions

**D1 — tfjs is removed without replacement (no dfLib).** grep over `src/` and
`test/` shows zero `tensorflow`/`tfjs` imports; the dep exists only in
`package.json`/`package-lock.json`. dfLib is a DataFrame engine;
xlsxReader produces plain arrays and needs none of it — pulling it in would
break the companion-repo contract recorded in datencafe's OpenSpec config
("xlsxReader — dependency-light .xlsx parser (jszip only)"). Alternative
considered: return a dfLib `DataFrame` from `readWorksheetByName` — rejected:
it would invert the dependency direction, force datencafe call-site changes
and re-couple the two packages; the consumer already wraps the arrays in its
own DataFrame. Removed deps: `@tensorflow/tfjs-node` (devDeps, incl. the whole
tfjs lockfile chain); kept deps: `jszip`, `axios` (BrowserFetch), dev tooling.

**D2 — Culling as a post-parse pass over the existing row walk, cell refs
untouched.** Keep the current parsing (document-order `<row>` iteration,
cell `r`-ref to column index, shared/inline-string handling), then:
1. Build each row as an array with its highest used column index; track the
   global maximum non-empty column index across all rows (header included).
2. Empty cell = `null` | `""` | whitespace-only string; numeric-looking
   strings (including `"0"`) are non-empty values.
3. Rows with no non-empty cell are dropped anywhere (leading, interleave,
   trailing); the first kept row becomes the header.
4. Table width = max non-empty column + 1; all rows are null-padded/truncated
   to that width. (Truncation only matters for cells below a valueless cell's
   ref — no value can exceed the width by construction.)
5. Columns where every row (header included) is empty are dropped.
Alternatives considered: (a) reconstruct row positions from the `row r`
attribute and blank gaps before culling — rejected: output order equals
document order in both variants once gaps are compacted, and phantom gap rows
immediately drop again, so it only adds producer-dependence; (b) trust
`<dimension ref>` for the span — rejected: producers emit oversized/wrong
dimensions (up to `A1:AMJ1048576`); (c) cull columns by header width as today
— rejected: silently drops real data columns right of a short header, and an
all-empty first row collapses the whole table via the zero-column clamp today.

**D3 — Column span from non-empty cells widens output (kept as an explicit
spec guarantee).** A data column with an empty header survives with `null`
header; datencafe's `LoadExcel` already tolerates this (it pads short rows,
replaces a `null`/undefined first header with `"Index"`, coerces numeric
strings after the fact). No consumer code change required; payload shrinks
instead of growing because ghost rows/columns disappear with it.

**D4 — Test harness borrowed from datencafe (plain jsdom vitest).**
`vitest.config.ts` keeps `environment: 'jsdom'` (needed for DOMParser),
`globals: true`, `assetsInclude`, and drops the whole `browser` block;
`test` script becomes `vitest run`, `test:watch` becomes `vitest` (datencafe
scripts). DevDeps `@vitest/browser` and `@vitest/browser-webdriverio` are
removed with the browser block; the repo's jsdom `^27` pin stays (datencafe's
jsdom 31 line covers Vue component tests we do not have — no need to bump).
Justification: the webdriverio/firefox provider requires geckodriver and a
display, which blocked verification entirely in plain environments; the
plain-jsdom configuration was validated during planning (all 6 existing tests
pass). jsdom provides `DOMParser`; Node's global `fetch`/`Response`/`Blob`
serve the fetch-mock fixture loading.

**D5 — Fixtures as generated .xlsx via the existing generator.** Extend
`test/generate-fixtures.mjs` (same builder helpers, committed assets) with
sheets exercising: trailing + interleaved valueless `<row>` elements,
styled-only header cells beyond data, empty first row with the real header
further down, short header vs wide data, whitespace-only cells, an entirely
empty sheet. Existing sheet-resolution fixtures must keep passing unchanged —
their rows all carry values, which also pins the D2 behaviour against
regressions in resolution.

## Risks / Trade-offs

- [Output-shape change surprises existing consumers (BREAKING)] → version
  bump to 0.2.0 with tag `v0.2.0`; the semantic change is the point of the
  requirement; the only known consumer (datencafe) is verified compatible in
  D3, and its empty-row warning/report code simply stops firing (harmless
  no-op).
- [Whitespace-only strings treated as empty] → matches the datencafe
  consumer's `dropEmpty` semantics (`String(c).trim() === ""`), so both layers
  agree; numeric `"0"` stays non-empty and is spec'd as a scenario.
- [jsdom lacks some browser globals] → suite currently only uses `DOMParser`,
  `fetch`, `Response`, `Blob`; validated green during planning. If a future
  test needs deeper browser emulation, datencafe-style selective polyfills go
  into `test/setup.ts` (currently empty).
- [Truncating/padding to the union width reshapes sparse rows] → spec'd
  behaviour ("cells may be empty but not full rows or columns"); datencafe
  must operate on rectangular tables anyway (it pads itself today).

## Migration Plan

1. Harness switch (D4) so the suite runs locally — baseline green.
2. Parser culling (D2) + fixtures/tests (D5) — spec scenarios become tests.
3. Dependency removal (D1) + lockfile refresh; confirm tfjs gone from the tree.
4. Version bump to `0.2.0`, typedoc regeneration; full `vitest run` + `tsc` build.
5. Owner pushes tag `v0.2.0`; datencafe bumps its `xlsxreader` pin in its own
   change (the current `semver:~0.1.0` constraint will no longer match a
   published `0.2.0`, so it needs `~0.2.0`). Rollback: revert tag `v0.2.0`;
   consumers pin by tag range so nothing moves without their change.

## Open Questions

None — the harness question was resolved by datencafe's existing setup
(user directive: "borrow testing framework from datencafe project"), validated
runnable during planning.
