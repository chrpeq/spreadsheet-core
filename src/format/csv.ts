import type { Cell, Workbook } from '../core/workbook.js'
import { createWorkbook, deriveDisplayValue, setCell } from '../core/workbook.js'
import { parseRawValue } from '../core/coerce.js'
import { randomId } from '../core/id.js'
import { makeDiagnostic, type ImportDiagnostic } from './diagnostic.js'

/**
 * RFC 4180-flavored CSV import + export.
 *
 * Sizing state (column widths, row heights, hidden rows/columns, frozen
 * panes) is intentionally a no-op in both directions: CSV has no
 * representation for layout, so it is neither read nor written. Use `.xwbk`
 * or `.xlsx` when layout fidelity matters.
 *
 * Read is tolerant: auto-detects delimiter from `,` / `;` / `\t`, strips a
 * leading UTF-8 BOM, accepts CRLF / LF / CR line endings, handles `""`
 * escaped quotes inside quoted fields, allows embedded newlines inside
 * quoted fields, treats blank lines as blank rows.
 *
 * Write is strict: comma delimiter by default, quote-only-when-needed
 * (quotes a field iff it contains the delimiter, a quote, CR, or LF),
 * CRLF line endings (RFC 4180-compliant). Booleans render as `TRUE`/
 * `FALSE`; blank cells render as empty strings; errors render as their
 * code (e.g. `#DIV/0!`).
 *
 * Out of scope: multi-sheet CSV (real Excel multi-sheet export is a
 * ZIP of per-sheet CSVs — not standard), schema/header inference,
 * locale-specific number/date parsing.
 */

const DEFAULT_DELIMITER = ','
const CANDIDATE_DELIMITERS: readonly string[] = [',', ';', '\t']
const BOM = '﻿'

export type ParseCsvOptions = {
  /** Force a specific delimiter; bypasses auto-detection. */
  delimiter?: string
}

export type ParseCsvResult = {
  rows: string[][]
  delimiter: string
  diagnostics: ImportDiagnostic[]
}

export type CsvErrorCode = 'INPUT_TOO_LARGE'

export class CsvError extends Error {
  readonly code: CsvErrorCode
  constructor(code: CsvErrorCode, message: string) {
    super(message)
    this.name = 'CsvError'
    this.code = code
  }
}

/** Default CSV input cap: 25 Mi characters. */
export const MAX_CSV_INPUT_CHARS = 25 * 1024 * 1024

export type CsvToWorkbookOptions = {
  /** Input-size guard in characters. Default MAX_CSV_INPUT_CHARS. */
  maxInputChars?: number
  delimiter?: string
  /** Workbook id to use (defaults to a random UUID). */
  workbookId?: string
  /** Workbook name. Default `'Imported CSV'`. */
  workbookName?: string
  /** Sheet id to use (defaults to a random UUID). */
  sheetId?: string
  /** Sheet name. Default `'Sheet1'`. */
  sheetName?: string
  /** ISO timestamp written to workbook + cells. Default `new Date().toISOString()`. */
  createdAt?: string
}

export type WorkbookToCsvOptions = {
  /** Which sheet to export. Defaults to the sheet with index 0. */
  sheetId?: string
  /** Delimiter to use on write. Default `,`. */
  delimiter?: string
  /** Line terminator. Default `\r\n` (RFC 4180-compliant). */
  lineTerminator?: '\r\n' | '\n'
  /**
   * Range export: emit only this inclusive 0-based span instead of the
   * populated bounding box.
   */
  range?: { startRow: number; endRow: number; startColumn: number; endColumn: number }
}

/**
 * Parse a CSV input string into a 2D string grid. Auto-detects delimiter
 * unless one is provided. Emits diagnostics for non-fatal anomalies
 * (jagged rows, empty input). Never throws — every parseable input
 * returns a result.
 */
export function parseCsv(input: string, options: ParseCsvOptions = {}): ParseCsvResult {
  const diagnostics: ImportDiagnostic[] = []
  let text = input
  if (text.startsWith(BOM)) text = text.slice(BOM.length)
  if (text.length === 0) {
    diagnostics.push(makeDiagnostic('csv.empty_input', 'info', 'Input is empty; produced 0 rows'))
    return { rows: [], delimiter: options.delimiter ?? DEFAULT_DELIMITER, diagnostics }
  }

  const delimiter = options.delimiter ?? detectDelimiter(text)
  const rows = parseRows(text, delimiter)

  const widths = new Set(rows.map((r) => r.length))
  if (widths.size > 1) {
    const maxWidth = Math.max(...widths)
    diagnostics.push(
      makeDiagnostic(
        'csv.jagged_rows',
        'warn',
        `Rows have varying column counts (max ${maxWidth}); shorter rows will be padded with blanks`,
      ),
    )
    for (const row of rows) {
      while (row.length < maxWidth) row.push('')
    }
  }
  return { rows, delimiter, diagnostics }
}

/**
 * True iff `record` contains at least one candidate delimiter OUTSIDE quoted
 * fields: the streaming import path must lock its
 * delimiter only on a real outside-quote match — `"TITLE; not delimiter"`
 * must not pin the default comma ahead of semicolon data rows.
 */
export function recordHasDelimiterCandidate(record: string): boolean {
  return CANDIDATE_DELIMITERS.some((candidate) => countDelimiterOutsideQuotes(record, candidate) > 0)
}

function detectDelimiter(text: string): string {
  // Score each candidate by counting occurrences on the first 5 non-blank
  // rows. The candidate that produces the most consistent column count wins.
  const sample = text
    .split(/\r\n|\r|\n/)
    .filter((l) => l.length > 0)
    .slice(0, 5)
  let best: { delimiter: string; score: number } = { delimiter: DEFAULT_DELIMITER, score: -1 }
  for (const candidate of CANDIDATE_DELIMITERS) {
    const counts = sample.map((line) => countDelimiterOutsideQuotes(line, candidate))
    if (counts.length === 0 || counts.every((c) => c === 0)) continue
    // Score = total occurrences (consistency tiebreak by less variance)
    const total = counts.reduce((s, c) => s + c, 0)
    const allSame = counts.every((c) => c === counts[0])
    const score = total * (allSame ? 2 : 1)
    if (score > best.score) best = { delimiter: candidate, score }
  }
  return best.delimiter
}

function countDelimiterOutsideQuotes(line: string, delimiter: string): number {
  let inQuotes = false
  let n = 0
  for (let i = 0; i < line.length; i += 1) {
    const ch = line[i]
    if (ch === '"') {
      if (inQuotes && line[i + 1] === '"') {
        i += 1
        continue
      }
      inQuotes = !inQuotes
      continue
    }
    if (!inQuotes && line.startsWith(delimiter, i)) {
      n += 1
      i += delimiter.length - 1
    }
  }
  return n
}

/**
 * State-machine row parser. Handles quoted fields, escaped quotes, embedded
 * newlines, and the three common line-ending flavors.
 */
function parseRows(text: string, delimiter: string): string[][] {
  const rows: string[][] = []
  let row: string[] = []
  let field = ''
  let inQuotes = false
  const len = text.length

  for (let i = 0; i < len; i += 1) {
    const ch = text[i]
    if (inQuotes) {
      if (ch === '"') {
        if (text[i + 1] === '"') {
          field += '"'
          i += 1
        } else {
          inQuotes = false
        }
      } else {
        field += ch
      }
      continue
    }
    if (ch === '"') {
      inQuotes = true
      continue
    }
    if (text.startsWith(delimiter, i)) {
      row.push(field)
      field = ''
      i += delimiter.length - 1
      continue
    }
    if (ch === '\r') {
      row.push(field)
      field = ''
      rows.push(row)
      row = []
      if (text[i + 1] === '\n') i += 1
      continue
    }
    if (ch === '\n') {
      row.push(field)
      field = ''
      rows.push(row)
      row = []
      continue
    }
    field += ch
  }

  // Flush final field/row. Avoid emitting a trailing empty row from a
  // final newline.
  if (field.length > 0 || row.length > 0) {
    row.push(field)
    rows.push(row)
  }
  return rows
}

/**
 * Build a single-sheet `Workbook` from a CSV input string. Cells are
 * type-coerced via `parseRawValue` — empty becomes blank, `TRUE`/`FALSE`
 * become booleans, finite numbers become numbers, everything else stays
 * as strings.
 */
export function csvToWorkbook(
  input: string,
  options: CsvToWorkbookOptions = {},
): { workbook: Workbook; diagnostics: ImportDiagnostic[] } {
  const maxChars = options.maxInputChars ?? MAX_CSV_INPUT_CHARS
  if (input.length > maxChars) {
    throw new CsvError('INPUT_TOO_LARGE', `CSV input is ${input.length} characters, exceeds cap ${maxChars}`)
  }
  const { rows, diagnostics } = parseCsv(input, options.delimiter ? { delimiter: options.delimiter } : {})
  const createdAt = options.createdAt ?? new Date().toISOString()
  const workbook = createWorkbook({
    id: options.workbookId ?? randomId('csv'),
    name: options.workbookName ?? 'Imported CSV',
    createdAt,
    initialSheetId: options.sheetId ?? randomId('csv'),
    initialSheetName: options.sheetName ?? 'Sheet1',
  })

  if (rows.length === 0) {
    return { workbook, diagnostics }
  }

  const sheet = workbook.sheets[0]
  const rowCount = Math.max(sheet.rowCount, rows.length)
  const columnCount = Math.max(sheet.columnCount, Math.max(...rows.map((r) => r.length)))
  sheet.rowCount = rowCount
  sheet.columnCount = columnCount

  for (let r = 0; r < rows.length; r += 1) {
    for (let c = 0; c < rows[r].length; c += 1) {
      const raw = rows[r][c]
      if (raw === '') continue // skip blanks — keep the cells map sparse
      const computedValue = parseRawValue(raw)
      const cell: Cell = {
        rawValue: raw,
        formula: null,
        computedValue,
        displayValue: deriveDisplayValue(computedValue),
        valueType: computedValue.kind,
        styleId: null,
        style: null,
        numberFormat: null,
        error: null,
        updatedAt: createdAt,
      }
      setCell(sheet, { row: r, column: c }, cell)
    }
  }

  return { workbook, diagnostics }
}

/**
 * Serialize a single sheet of a `Workbook` to a CSV string. RFC 4180:
 * fields are quoted iff they contain the delimiter, a quote, CR, or LF;
 * inner quotes are doubled.
 */
export function workbookToCsv(workbook: Workbook, options: WorkbookToCsvOptions = {}): string {
  return Array.from(workbookToCsvLines(workbook, options)).join(options.lineTerminator ?? '\r\n')
}

/**
 * Row-by-row CSV emission for streaming export: yields one line per row
 * WITHOUT the terminator so very large workbooks can stream through a
 * ReadableStream instead of materialising one giant string.
 */
export function* workbookToCsvLines(workbook: Workbook, options: WorkbookToCsvOptions = {}): Generator<string> {
  const sheet =
    options.sheetId !== undefined
      ? workbook.sheets.find((s) => s.id === options.sheetId)
      : workbook.sheets.slice().sort((a, b) => a.index - b.index)[0]
  if (!sheet) return
  const delimiter = options.delimiter ?? DEFAULT_DELIMITER

  let startRow = 0
  let startCol = 0
  let maxRow = -1
  let maxCol = -1
  if (options.range) {
    startRow = Math.max(0, options.range.startRow)
    startCol = Math.max(0, options.range.startColumn)
    maxRow = Math.min(options.range.endRow, sheet.rowCount - 1)
    maxCol = Math.min(options.range.endColumn, sheet.columnCount - 1)
  } else {
    // Bounding box from populated cells (not the sheet's nominal extents,
    // which include blank trailing rows we shouldn't emit).
    for (const key of sheet.cells.keys()) {
      const [r, c] = key.split(':').map(Number)
      if (r > maxRow) maxRow = r
      if (c > maxCol) maxCol = c
    }
  }
  if (maxRow < startRow || maxCol < startCol) return

  for (let r = startRow; r <= maxRow; r += 1) {
    const fields: string[] = []
    for (let c = startCol; c <= maxCol; c += 1) {
      const cell = sheet.cells.get(`${r}:${c}`)
      fields.push(cell ? renderCell(cell, delimiter) : '')
    }
    yield fields.join(delimiter)
  }
}

function renderCell(cell: Cell, delimiter: string): string {
  const value = cell.computedValue
  let raw: string
  switch (value.kind) {
    case 'blank':
      return ''
    case 'number':
      raw = Number.isFinite(value.value) ? String(value.value) : ''
      break
    case 'string':
      raw = value.value
      break
    case 'boolean':
      raw = value.value ? 'TRUE' : 'FALSE'
      break
    case 'error':
      raw = value.code
      break
  }
  return quoteIfNeeded(raw, delimiter)
}

function quoteIfNeeded(field: string, delimiter: string): string {
  if (
    field.length === 0 ||
    field.includes(delimiter) ||
    field.includes('"') ||
    field.includes('\n') ||
    field.includes('\r')
  ) {
    if (field.length === 0) return ''
    return `"${field.replace(/"/g, '""')}"`
  }
  return field
}

/**
 * Stateful, quote-aware CSV record splitter for streaming import. Feed it
 * decoded text chunks in arrival order; it emits complete records (lines)
 * as soon as their terminating newline arrives, holding back only the
 * unterminated tail — including newlines inside quoted fields, which are NOT
 * record boundaries. flush() returns the final unterminated record, if any.
 */
export function createCsvRecordSplitter(): {
  push: (chunk: string) => string[]
  flush: () => string | null
} {
  let tail = ''
  let inQuotes = false
  // A record ended on a bare \r at a chunk boundary — a \n opening the next
  // chunk belongs to that same \r\n terminator, not a fresh blank record.
  let skipLeadingNewline = false
  return {
    push(chunk: string): string[] {
      const records: string[] = []
      const text = tail + chunk
      let start = 0
      // The carried tail was already scanned — resuming past it keeps the
      // persisted quote state correct (rescanning would double-toggle on a
      // quote that opened in a previous chunk).
      let i = tail.length
      if (skipLeadingNewline) {
        skipLeadingNewline = false
        // Only reachable with an empty tail (the \r was the chunk's last
        // char, so everything before it was emitted).
        if (text[i] === '\n') {
          start = i + 1
          i += 1
        }
      }
      const n = text.length
      while (i < n) {
        const ch = text[i]
        if (ch === '"') {
          inQuotes = !inQuotes
          i += 1
          continue
        }
        if (inQuotes) {
          i += 1
          continue
        }
        if (ch === '\n') {
          records.push(text.slice(start, i))
          i += 1
          start = i
          continue
        }
        if (ch === '\r') {
          // Parity with parseCsv: \r and \r\n are record boundaries too.
          records.push(text.slice(start, i))
          if (i + 1 < n) {
            i += text[i + 1] === '\n' ? 2 : 1
          } else {
            i += 1
            skipLeadingNewline = true
          }
          start = i
          continue
        }
        i += 1
      }
      tail = text.slice(start)
      return records
    },
    flush(): string | null {
      if (tail.length === 0) return null
      const record = tail
      tail = ''
      return record
    },
  }
}
