# spreadsheet-core

A headless spreadsheet engine in TypeScript: formula lexer, parser and
evaluator, a dependency graph with cycle detection, an operation log whose
entries can be inverted for undo and replayed deterministically, and CSV,
XLSX and `.xwbk` import/export. It has no UI and no runtime dependencies in
its core; a host application supplies storage, transport and permissions.

It was extracted from TaskRox, the author's project-management web
application, where it was built to let users edit, calculate, import and
export spreadsheet data inside the app instead of leaving for Excel Online or
Google Sheets.

## What it is for

A web application that stores workbooks on a server and lets several people
edit them needs more than a formula evaluator. Every edit has to be an
append-only record that the server can validate, store, replay and undo;
formulas must recalculate the same way on every replay; imported files are
untrusted input. This package provides those parts and nothing else: a host
builds operations, calls `applyOperation`, persists the op and serves the
log.

## How it differs from common alternatives

- **HyperFormula** has a much larger function library and a mature
  calculation engine; it is dual-licensed (GPLv3 or commercial). This package
  is source-available under the Business Source License 1.1, smaller (87
  functions), and centred on the operation log rather than on a calculation
  API.
- **SheetJS** and **ExcelJS** read and write files; they do not evaluate
  formulas or model edits. This package uses ExcelJS for `.xlsx` I/O.
- **Univer** and similar products are full spreadsheet applications with UI.
  This is only the engine.

What it does have: every edit is an invertible, replayable operation, with a
property-based test that replays and undoes random logs of structural and
value edits; a native `.xwbk` container with a SHA-256
checksum and inflation caps; and a test that fails if any module reaches for a
UI framework, a server runtime or a browser global. What it does not have is
breadth: see [Known limitations](#known-limitations).

## Install and run from a clean shell

The repository is `https://github.com/chrpeq/spreadsheet-core`. Its
companion page, `https://rpeq.com.au/ai-system/spreadsheet-core`, carries the
downloadable archive of the same files.

Requirements: Node.js 24 or later (`engines` declares `>=24`; tested on
24.18.0 and 26.10.0) and pnpm 12 (`packageManager` pins 12.18.0). The suite
also ran on Node 20.19.6 (27 files, 691 passed, 24 December 2026), but that
line is outside the declared range and is not supported.

```sh
pnpm install --frozen-lockfile
pnpm test            # vitest run: the full suite, no network, no database
pnpm run typecheck   # tsc --noEmit over src and test (unused code is an error)
pnpm run lint        # typecheck, then prettier --check (formatting)
pnpm run build       # tsc → dist/ (ESM + .d.ts)
pnpm run example     # build, then run examples/quickstart.mjs against dist/
```

Using it from another project: the package is not published to npm, so
build it first and add it by path. `exports` points at `dist/`, which the
`files` list includes.

```sh
# in a clone or unpacked archive of this repository
pnpm install --frozen-lockfile && pnpm run build
# in your project
pnpm add ../spreadsheet-core       # core and CSV: no third-party code
pnpm add exceljs                   # only if you import spreadsheet-core/xlsx
pnpm add jszip                     # only if you import spreadsheet-core/xwbk
```

## Entry points

| Import | Contents | Needs |
|---|---|---|
| `spreadsheet-core` | Workbook model, formula engine, dependency graph, operations, snapshots, undo helpers | nothing |
| `spreadsheet-core/csv` | `parseCsv`, `csvToWorkbook`, `workbookToCsv`, `workbookToCsvLines`, `createCsvRecordSplitter` | nothing |
| `spreadsheet-core/xlsx` | `xlsxToWorkbook`, `workbookToXlsx`, `xlsxContainsVbaProject` | optional peer `exceljs` ^4.4.0 |
| `spreadsheet-core/xwbk` | `exportWorkbookToXwbk`, `importWorkbookFromXwbk` | optional peer `jszip` ^3.10.1 |

## Example

[`examples/quickstart.mjs`](examples/quickstart.mjs) runs end to end:

```js
import { applyOperation, createWorkbook, getCell, invertOperation } from 'spreadsheet-core'

const wb = createWorkbook({ id: 'demo', name: 'Demo', createdAt: '2026-01-01T00:00:00.000Z', initialSheetId: 'sheet-1' })
applyOperation(wb, {
  operationId: 'op-1', workbookId: 'demo', sequence: 1, baseSequence: 0,
  actorId: 'operator', clientOperationId: 'client-1', operationVersion: 1,
  createdAt: '2026-01-01T00:00:00.000Z',
  operationType: 'SET_CELL_VALUE',
  payload: {
    sheetId: 'sheet-1', address: { row: 0, column: 0 },
    rawValue: '=1+2', formula: '=1+2', computedValue: { kind: 'blank' },
    oldRawValue: null, oldFormula: null, oldComputedValue: { kind: 'blank' },
  },
})
getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue // { kind: 'number', value: 3 }
```

Output of `pnpm run example`:

```text
total             { kind: 'number', value: 2200 }
after edit        { kind: 'number', value: 3300 }
after undo        { kind: 'number', value: 2200 }
replay identical  true
cycle             { kind: 'error', code: '#CYCLE!' }
csv               ["Labour,1200","Plant,800","Total,2200"]
xwbk bytes        910
ok
```

## How it works

### Modules

```text
src/
  index.ts                  core entry point
  core/
    address.ts              A1 notation ↔ { row, column }; sheet-name quoting in formula text
    workbook.ts             Workbook / Sheet / Cell model, validators, protection, named ranges
    operation.ts            re-exports the three operation modules below
    operation-types.ts      the 29 operation types, OperationError
    operation-apply.ts      applyOperation (one handler per type), replayOperations
    operation-validate.ts   payload validators, run before any mutation
    operation-invert.ts     invertOperation (one inverse builder per type)
    structural.ts           row/column insert and delete across cells, sizing, ranges, formulas
    full-recalc.ts          re-evaluate every formula in dependency order after an op
    recalc.ts               dependency-graph API for targeted recalculation
    workbook-eval.ts        evaluation context shared by both recalculation paths
    serialize.ts            WorkbookSnapshot (de)serialisation and validation
    capture.ts              capture state a delete destroys, so the delete can be inverted
    undo-log.ts             rebuild an actor's undo/redo stacks from the persisted log
    format.ts               number-format rendering (0.00, #,##0, 0%, $, dates), ISO date parsing
    coerce.ts               raw input string → typed value
    id.ts                   random ids for importers
    formula/                lexer, parser (AST), evaluator, dependency graph, rewrite, limits,
                            functions-*.ts (one module per function group) and their shared helpers
  format/                   csv.ts, xlsx.ts, xwbk.ts, diagnostic.ts
```

### Operation model

The workbook is a pure function of its operation log. Every change — a cell
value, a style, a row insert, a sheet rename, a named range — is an
`Operation`:

```ts
{
  operationId: string          // unique id
  workbookId: string
  sequence: number             // must be exactly currentSequence + 1
  baseSequence: number | null  // optimistic-concurrency check; null skips it
  actorId: string
  clientOperationId: string    // idempotency key (see deduplicateByClientOperationId)
  operationType: OperationType
  operationVersion: number
  payload: { ...type-specific, derived?: boolean }
  createdAt: string            // ISO time; also the clock for TODAY()/NOW()
}
```

```text
host builds op ──► applyOperation(workbook, op)
                     │ 1 check sequence and baseSequence
                     │ 2 validate the whole payload (bounds, shapes)     ─► OperationError, no change
                     │ 3 mutate model; structural ops rewrite formula text
                     │ 4 re-evaluate formulas in dependency order (#CYCLE! on loops)
                     ▼
host appends op to the log ──► replayOperations(createWorkbook(...), log) == workbook
                           └─► invertOperation(op) gives the undo op to append
```

Rules the engine enforces:

1. **Strict order.** `applyOperation` rejects an op whose `sequence` is not
   `currentSequence + 1` (`OperationError` code `OUT_OF_ORDER`), whose
   `baseSequence` is stale (`STALE_BASE_SEQUENCE`) or whose `workbookId` is
   another workbook's (`WORKBOOK_MISMATCH`). The host serialises appends;
   there is no merge of concurrent edits.
2. **Validate before mutate.** The whole payload is checked (addresses in
   bounds, value and style shapes, text fields, ids and names, sizes,
   protected and named ranges, every entry of a paste, restore payloads)
   before anything changes, so a rejected op leaves the workbook exactly as
   it was. `OperationError` is the only error `applyOperation` throws: a
   rejected payload has code `INVALID_OPERATION`, and the model or snapshot
   validator's own error (`WorkbookError`, `SerializeError`) is its `cause`.
3. **Computed values are recomputed.** The `computedValue` a builder sends
   for a formula cell is advisory: value and structural ops re-evaluate every
   formula in dependency order, using `createdAt` as the clock, so a replay on
   another machine produces identical values.
4. **Deterministic replay.** `replayOperations(createWorkbook(...), log)`
   reproduces the workbook exactly. A property-based test builds seeded
   random logs against the live workbook (referencing and cross-sheet
   formulas, row and column inserts and deletes with captured state, pastes,
   range clears, sheet renames) and checks after every op that the workbook
   passes its own snapshot validator and holds no stale value, that the log
   replays to the same state, and that undoing every op restores the start.
5. **Undo is an appended inverse.** `invertOperation(op)` returns the op that
   reverses `op` (or `null` for ops that cannot be inverted). An undo appends
   `[inverse, UNDO marker]`; a redo appends `[replay, REDO marker]`. Deletes
   carry captured state (`captureDeleteState`, `captureSheetState`) so that
   their inverse restores the cells, formulas that would have become `#REF!`,
   protection and named ranges. `rebuildUndoStacks(log, actorId)` rebuilds
   one actor's stacks after a reload; ops marked `derived` (recalc fan-out,
   undo machinery) never enter a stack.
6. **Permissions are the host's.** Protected ranges are data; whether an
   actor may write inside one is decided by the host before append. Apply
   never checks permissions, so replay never depends on who is asking.

The 29 operation types: `CREATE_WORKBOOK`, `RENAME_WORKBOOK`, `CREATE_SHEET`,
`RENAME_SHEET`, `DELETE_SHEET`, `MOVE_SHEET`, `SET_CELL_VALUE`, `CLEAR_CELL`,
`SET_CELL_STYLE`, `SET_CELL_FORMAT`, `INSERT_ROW`, `DELETE_ROW`,
`INSERT_COLUMN`, `DELETE_COLUMN`, `RESIZE_ROW`, `RESIZE_COLUMN`,
`SET_COLUMN_WIDTH`, `SET_ROW_HEIGHT`, `SET_ROW_HIDDEN`, `SET_COLUMN_HIDDEN`,
`SET_FROZEN`, `SET_PROTECTED_RANGES`, `SET_NAMED_RANGE`, `PASTE_RANGE`,
`CLEAR_RANGE`, `UNDO`, `REDO`, `CREATE_SNAPSHOT`, `RESTORE_SNAPSHOT`.

Structural ops rewrite formula text: inserting a row above `A5` turns
`=A5` into `=A6`; deleting the row a reference points into turns it into
`#REF!`; a range endpoint inside a deleted band contracts the range; renaming
a sheet rewrites `='Old name'!A1`, quoting the new name when it would not
read as a bare sheet name (`'2026'!A1`, `'TRUE'!A1`, `'My data'!A1`), and
recalculates so a formula that already named the new sheet resolves. Spacing,
casing and string literals outside the rewritten references are preserved
byte for byte.

### Formula grammar

Precedence from lowest to highest; `^` is right-associative and unary minus
binds tighter than `^` (so `-2^2` is 4, as in Excel).

```ebnf
formula     = [ "=" ] comparison ;
comparison  = concat { ( "=" | "<>" | "<" | "<=" | ">" | ">=" ) concat } ;
concat      = additive { "&" additive } ;
additive    = term { ( "+" | "-" ) term } ;
term        = power { ( "*" | "/" ) power } ;
power       = unary [ "^" power ] ;
unary       = ( "-" | "+" ) unary | postfix ;
postfix     = primary { "%" } ;
primary     = number | string | boolean | error
            | "(" comparison ")"
            | reference [ ":" reference ]
            | identifier "(" [ comparison { "," comparison } ] ")"
            | identifier ;                        (* named range *)
reference   = [ sheet "!" ] [ "$" ] letters [ "$" ] digits ;
sheet       = name | "'" { character | "''" } "'" ;
number      = digits [ "." digits ] [ exponent ] | "." digits [ exponent ] ;
exponent    = ( "e" | "E" ) [ "+" | "-" ] digits ;
string      = '"' { character | '""' } '"' ;
boolean     = "TRUE" | "FALSE" ;                  (* case-insensitive *)
error       = "#DIV/0!" | "#VALUE!" | "#REF!" | "#NAME?" | "#N/A" | "#NUM!" | "#CYCLE!" ;
identifier  = ( letter | "_" ) { letter | digit | "_" | "." | "$" } ;
```

Notes: a reference-shaped identifier followed by `(` is a function call
(`LOG10(100)`); the two ends of a range may not name different sheets; function names
are case-insensitive; string comparison is case-insensitive and by code point,
never by the host's locale; booleans compare above numbers and strings. Text
used as a number must be a plain decimal or scientific numeral (`" 12 "`,
`"1.5e3"`): `"0x10"`, `"1_000"` and `"Infinity"` are `#VALUE!`. A result that
overflows or is not a real number (`2^1024`, `(-8)^(1/3)`) is `#NUM!`, so every
stored value can be serialised. `ROUND` rounds halves away from zero at
15 significant digits, as Excel does (`ROUND(-2.5, 0)` is -3, `ROUND(1.005, 2)`
is 1.01). References must lie inside Excel's grid
(1,048,576 rows × 16,384 columns) or the formula is `#REF!`, and a single
range or named range may span at most 1,048,576 cells or the formula is
`#NUM!` (`src/core/formula/limits.ts`).

### Functions (87)

| Group | Functions |
|---|---|
| Aggregate | `SUM` `AVERAGE` `MIN` `MAX` `COUNT` `COUNTA` `COUNTBLANK` |
| Conditional aggregate | `SUMIF` `SUMIFS` `COUNTIF` `COUNTIFS` `AVERAGEIF` `AVERAGEIFS` |
| Logical | `IF` `AND` `OR` `NOT` `IFERROR` |
| Lookup | `VLOOKUP` `XLOOKUP` `INDEX` `MATCH` |
| Text | `LEN` `CONCAT` `TEXTJOIN` `TEXT` `LEFT` `RIGHT` `MID` `TRIM` `UPPER` `LOWER` `PROPER` `SUBSTITUTE` `REPLACE` `FIND` `SEARCH` `REPT` `VALUE` |
| Date | `TODAY` `NOW` `DATE` `YEAR` `MONTH` `DAY` `EOMONTH` `WEEKDAY` `WEEKNUM` `NETWORKDAYS` `WORKDAY` `DAYS` `DATEDIF` |
| Math | `ABS` `ROUND` `ROUNDUP` `ROUNDDOWN` `MOD` `POWER` `SQRT` `CEILING` `FLOOR` `INT` `TRUNC` `SIGN` `EXP` `LN` `LOG` `LOG10` `PI` |
| Statistical | `MEDIAN` `MODE` `STDEV` `STDEV.P` `STDEVP` `VAR` `VAR.P` `VARP` `PERCENTILE` `RANK` `LARGE` `SMALL` |
| Financial | `PMT` `FV` `PV` `NPV` `IRR` `RATE` |

`FUNCTION_REGISTRY` and `FUNCTION_NAMES` expose the list at runtime. Dates
are ISO strings (`yyyy-mm-dd`); there is no date cell kind and no Excel serial
dates. Date functions accept `yyyy-mm-dd`, `yyyy-mm-dd hh:mm[:ss]` (also with
`T`) and ISO timestamps with `Z` or an offset; text without a zone is read as
UTC, so results do not depend on the host's time zone, and other date text
is `#VALUE!`.

### Dependency graph and cycles

Each formula's references (ranges and named ranges expanded to cells) become
edges in a bidirectional `DependencyGraph`. Recalculation collects the
dependent closure of what changed and orders it with an iterative depth-first
search (no recursion, so long chains cannot overflow the stack). A cell on a
circular path is written as `#CYCLE!` instead of being evaluated; cells that
depend on a cycle without being part of it inherit the error. Breaking the
loop restores normal values on the next op.

### Formats

- **CSV** — RFC 4180: delimiter detection (`,` `;` tab), BOM strip, CRLF/LF/CR,
  quoted fields with embedded newlines; a streaming record splitter and a
  line generator for large files. One sheet; no layout.
- **XLSX** (via ExcelJS) — values, formulas with cached results, number
  formats, styles, sizes, hidden rows/columns, frozen panes, protection,
  single-area defined names. Anything dropped (merges, charts, rich text
  runs, hyperlink targets, macros) is reported as an `ImportDiagnostic`,
  never silently.
- **`.xwbk`** — a ZIP holding `manifest.json` (kind, version, workbook id,
  counts, SHA-256 of `workbook.json`) and `workbook.json` (the snapshot).
  Import treats the file as untrusted: it refuses a checksum mismatch, and it
  counts bytes while inflating so an entry over the per-entry cap, or a
  package over the compression-ratio cap, is refused part-way through
  rather than after full expansion.

### Format versions

Version 2 (current) writes the kinds `spreadsheet-core.workbook` and
`spreadsheet-core.xwbk.manifest`. Version 1 files — snapshots, operation logs
that embed snapshots, and `.xwbk` packages written before the extraction —
carry the kinds in `LEGACY_WORKBOOK_SNAPSHOT_SCHEMA` and
`LEGACY_XWBK_MANIFEST_SCHEMA`; they are still read, unchanged, and anything
written now is version 2. `upgradeSnapshot()` converts a stored version 1
snapshot. Each snapshot also carries the workbook's `formatVersion`
(`CURRENT_FORMAT_VERSION`, `0.1.0`), a label for the in-memory model that
hosts may store; nothing in the engine branches on it. A real version 1 package is kept as a test fixture
(`test/fixtures/legacy-v1.xwbk`).

## Configuration reference

Everything is configured per call; there are no environment variables or
files.

| Setting | Where | Default |
|---|---|---|
| `maxInputBytes` | `importWorkbookFromXwbk` options | 25 MiB |
| `maxEntryUncompressedBytes` | `importWorkbookFromXwbk` options | 50 MiB |
| `maxCompressionRatio` (inflated ÷ input bytes) | `importWorkbookFromXwbk` options | 100 |
| `maxSheets` | `importWorkbookFromXwbk` options | 100 |
| `maxCells` | `importWorkbookFromXwbk` options | 1,000,000 |
| `generator`, `exportedAt`, `compressionLevel` | `exportWorkbookToXwbk` options | `spreadsheet-core/<version>`, now, 6 |
| `maxInputBytes`, `maxCells` | `xlsxToWorkbook` options | 25 MiB, 500,000 |
| `creator` | `workbookToXlsx` options | `spreadsheet-core` |
| `maxInputChars`, `delimiter` | `csvToWorkbook` options | 25 Mi characters, auto-detect |
| `delimiter`, `lineTerminator`, `range` | `workbookToCsv` options | `,`, `\r\n`, populated bounding box |
| `now` | `EvalContext` for direct `evaluate` calls | `new Date()`; ops use `createdAt` |
| Sheet size for new workbooks | `DEFAULT_ROW_COUNT`, `DEFAULT_COLUMN_COUNT` | 1,000 × 50 (change with `RESIZE_ROW` / `RESIZE_COLUMN`) |
| Grid and range limits | `MAX_REFERENCE_ROWS`, `MAX_REFERENCE_COLUMNS`, `MAX_RANGE_CELLS` | 1,048,576, 16,384, 1,048,576 (constants) |

Errors are typed: `OperationError` (with a `code`, and the underlying error as
`cause`), `WorkbookError`, `SerializeError`, `AddressError`, `FormulaError`
(carries a `CellErrorCode`), and `CsvError`, `XlsxError`, `XwbkError` with a
`code` field.

The core entry point exports a named, curated API; the modules' other
exports are internal and may change.

## Tests

The suite runs in a plain Node environment with no environment file, no
request mocking, no database and no network.

- Unit tests for every module: lexer, parser, evaluator, all 87 functions
  (a table with one evaluated call per function must match `FUNCTION_NAMES`),
  dependency graph and cycles, every operation type and its inverse,
  bounds and payload validation, protection, named ranges, sizing, styles,
  snapshot validation, formula rewriting, CSV, XLSX, `.xwbk`, and a
  cross-format chain (CSV → `.xwbk` → `.xlsx` → CSV).
- `core-replay-fuzz.test.ts`: seeded random logs, built against the live
  workbook with real captures, must validate and hold no stale value after
  every op, replay to identical state, and undo back to the start.
- `core-operation-integrity.test.ts`: a rejected op changes nothing,
  `recalculatedRefs` is complete, every rejection is an `OperationError`,
  overflowing formulas stay storable, and sheet ids may contain `/`.
- `core-no-host-deps.test.ts`: fails if any module imports a UI framework, a
  server runtime or a browser global, if the core imports anything outside
  the package, or if a format adapter imports anything but its declared peer.
- `acceptance.test.ts`: circular references resolve to `#CYCLE!`
  through `applyOperation`; an oversized range is refused; a tampered `.xwbk`
  is refused; decompression bombs are refused part-way through inflation.
- `format-legacy.test.ts`: version 1 snapshots, operation logs and `.xwbk`
  packages still open.

Recorded result, 24 December 2026, from a fresh copy of this repository with
a fresh `pnpm install --frozen-lockfile`: `pnpm test` → **27 files, 691 tests
passed, 0 failed** on Node 24.18.0 (3.75 s) and on Node 26.10.0 (6.40 s). Of
those, `test/core-*` holds 584, the replay fuzz 16, `acceptance.test.ts` 14
and `format-legacy.test.ts` 13. On both Node lines the same run passed
`pnpm run typecheck`, `pnpm run lint` and `pnpm run build`, and ran
`examples/quickstart.mjs` against `dist/`, each with exit code 0.

## Known limitations

- **Recalculation is whole-workbook.** Every value or structural op
  re-evaluates all formulas, and range arguments are expanded cell by cell.
  Cost is linear in formulas × referenced cells: a single formula over the
  maximum 1,048,576-cell range took 1.7 s and about 640 MB on Node 26 in a
  measurement on the author's machine. A test round-trips a 3,000 × 20
  sheet through `.xwbk`; the engine is not built for large models.
- **No concurrent-edit merge.** Ops must arrive in strict sequence; there is
  no operational transform or CRDT.
- **Excel differences.** `^` is right-associative (`2^3^2` is 512; Excel gives
  64). No whole-column (`A:A`) or whole-row references, array formulas,
  dynamic arrays or spill. Dates are ISO strings, not serial numbers. The
  number-format engine supports a fixed subset (`0`, `0.00`, `#,##0`, `0%`,
  `$#,##0.00`, `@`, `yyyy-mm-dd`, `dd/mm/yyyy`, …), not sections, colours or
  conditions.
- **XLSX import is not bomb-proof.** ExcelJS inflates the whole package in
  memory; only the input-byte cap applies before that, and the cell cap after.
  Use `.xwbk` for untrusted round trips.
- **ExcelJS is ageing.** 4.4.0 (October 2023) is the current release; its
  dependency tree pulls deprecated packages (`fstream`, `rimraf` 2, `glob` 7,
  `uuid` 8) and one package without declared licence metadata (see
  [THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md)).
- **CSV** is single-sheet and does not infer headers or locale formats.
- **A deprecated second recalculation path.** `applyOperationWithRecalc`
  runs a targeted recalculation after `applyOperation`, which has already
  re-evaluated every formula and reported the changed cells in
  `recalculatedRefs`. It is marked `@deprecated`, kept for hosts written
  against it, and will be removed in the next major version; call
  `applyOperation` directly.
- **Undo does not re-expand a contracted range.** Deleting rows inside
  `SUM(A1:A5)` contracts it to `SUM(A1:A4)`; undoing the delete restores the
  deleted cells and every formula the delete turned into `#REF!`, but the
  contracted range stays contracted (as with a plain insert).
- **Not on npm.** The package name has not been checked for availability on
  the npm registry and nothing is published there; install by path as shown
  above.

## Maintenance status

The same engine runs inside the author's application; this repository is
its standalone extraction, maintained as the author uses it. It changes when
that application needs it to; issues are read; no release cadence is
promised and there is no npm publication.

## Authorship and AI role

Commissioned and directed by Craig Harris. The code was written by AI coding agents working through
recorded, phase-gated tasks: OpenAI Codex (GPT-5) drafted the original plan
and reviewed phases; Anthropic Claude Opus 4.7 implemented the engine, the
operation log and the file formats; Anthropic Claude Fable 5 completed and
hardened the remaining capabilities, with review passes before closure; and
Anthropic Claude Opus 5.5 extracted the engine into this standalone package
(new format version, typed adapter errors, streaming inflation caps, range
limits, tests and documentation).

## Licence

Business Source License 1.1 (`BUSL-1.1`) — see [LICENSE](LICENSE) for the
full text. The parameters for this version are:

| Parameter | Value |
|---|---|
| Licensor | Craig Harris |
| Licensed Work | spreadsheet-core 1.0.0, (c) 2026 Craig Harris |
| Additional Use Grant | None |
| Change Date | 2030-12-24 |
| Change License | GPL-2.0-or-later |

You may copy, modify and redistribute the code and make any non-production
use of it, such as development, testing, evaluation and research. Use in
production needs a commercial licence from the licensor. On the Change Date,
or on the fourth anniversary of this version's first public distribution if
that comes first, this version becomes available under GPL-2.0-or-later.

Third-party licences for the optional peers are in
[THIRD-PARTY-NOTICES.md](THIRD-PARTY-NOTICES.md).
