import ExcelJS from 'exceljs'
import type {
  Cell,
  CellErrorCode,
  CellStyle,
  CellValue,
  NamedRange,
  ProtectedRange,
  Workbook,
  Sheet,
} from '../core/workbook.js'
import {
  CELL_ERROR_CODES,
  createEmptySheetSizing,
  createWorkbook,
  isCellProtected,
  isValidNamedRangeName,
  MAX_NAMED_RANGES_PER_WORKBOOK,
  MAX_PROTECTED_RANGES_PER_SHEET,
  DEFAULT_COLUMN_COUNT,
  DEFAULT_ROW_COUNT,
  DEFAULT_ROW_HEIGHT_PX,
  deriveDisplayValue,
  MAX_COLUMN_WIDTH_PX,
  MAX_FONT_SIZE_PX,
  MAX_ROW_HEIGHT_PX,
  MIN_COLUMN_WIDTH_PX,
  MIN_FONT_SIZE_PX,
  MIN_ROW_HEIGHT_PX,
  setCell,
} from '../core/workbook.js'
import { parseRawValue } from '../core/coerce.js'
import { columnIndexToLabel, columnLabelToIndex, splitSheetReference } from '../core/address.js'
import { randomId } from '../core/id.js'
import { makeDiagnostic, type ImportDiagnostic } from './diagnostic.js'

/**
 * Basic `.xlsx` import/export via ExcelJS.
 *
 * Import scope:
 *  - Worksheet name, dimensions, and cell values
 *  - Cells: number, string, boolean, Date (rendered as ISO string), error
 *  - Formulas: text preserved; cached result trusted (NOT re-evaluated)
 *  - Number formats: passthrough — `numFmt` becomes `numberFormat`
 *  - Column widths, row heights, hidden rows/columns, frozen panes
 *  - Cell styles (bold, italic, underline, size, colours, alignment)
 *  - Sheet protection and single-area defined names
 *  - Hyperlinks: text extracted; URL dropped; diagnostic emitted
 *  - Rich text: flattened to plain string; diagnostic emitted
 *
 * Import non-scope (diagnostics emitted, content dropped):
 *  - VBA macros — ExcelJS strips them on load; a diagnostic is emitted when
 *    the package contains an `xl/vbaProject.bin` entry
 *  - Merged cells
 *  - Charts, pivot tables, conditional formatting, slicers
 *  - Images, embedded objects, comments
 *  - External workbook links
 *  - Named ranges with non-trivial refs
 *  - Defined data validations
 *
 * Export scope: mirrors import — sheets + cells + formulas + numFmt.
 * Workbook-level creator metadata defaults to `spreadsheet-core`.
 */

const GENERATOR_CREATOR = 'spreadsheet-core'

export type XlsxToWorkbookOptions = {
  workbookId?: string
  workbookName?: string
  createdAt?: string
  /** Input-byte guard. Default 25 MiB. */
  maxInputBytes?: number
  /** Populated-cell guard. Default 500,000 cells. */
  maxCells?: number
}

export const MAX_XLSX_INPUT_BYTES = 25 * 1024 * 1024
export const MAX_XLSX_CELLS = 500_000

/**
 * Detect an embedded VBA project without decompressing. `.xlsx`/.xlsm
 * packages are zip files whose entry paths are stored as plain bytes — the
 * literal `xl/vbaProject.bin` appearing anywhere in the package is the
 * canonical macro marker (ExcelJS strips the payload on load, so this is the
 * only reliable signal post-parse).
 */
export function xlsxContainsVbaProject(input: Uint8Array): boolean {
  const needle = 'xl/vbaProject.bin'
  const bytes =
    typeof TextEncoder !== 'undefined'
      ? new TextEncoder().encode(needle)
      : Uint8Array.from(needle, (c) => c.charCodeAt(0))
  outer: for (let i = 0; i + bytes.length <= input.length; i += 1) {
    for (let j = 0; j < bytes.length; j += 1) {
      if (input[i + j] !== bytes[j]) continue outer
    }
    return true
  }
  return false
}

export type XlsxErrorCode = 'INPUT_TOO_LARGE' | 'INVALID_XLSX' | 'TOO_MANY_CELLS'

export class XlsxError extends Error {
  readonly code: XlsxErrorCode
  constructor(code: XlsxErrorCode, message: string) {
    super(message)
    this.name = 'XlsxError'
    this.code = code
  }
}

export type XlsxToWorkbookResult = {
  workbook: Workbook
  diagnostics: ImportDiagnostic[]
}

export type WorkbookToXlsxOptions = {
  /** Override the workbook creator metadata. Default `'spreadsheet-core'`. */
  creator?: string
}

/**
 * Parse a `.xlsx` byte stream into a Workbook.
 *
 * Throws `XlsxError` if the input is too large, is not a readable `.xlsx`
 * package, or exceeds the cell cap. Otherwise returns a
 * Workbook plus a list of diagnostics for any best-effort conversions.
 */
export async function xlsxToWorkbook(
  input: Uint8Array | ArrayBuffer,
  options: XlsxToWorkbookOptions = {},
): Promise<XlsxToWorkbookResult> {
  const diagnostics: ImportDiagnostic[] = []
  const inputBytes = input instanceof Uint8Array ? input : new Uint8Array(input)
  const maxInputBytes = options.maxInputBytes ?? MAX_XLSX_INPUT_BYTES
  if (inputBytes.byteLength > maxInputBytes) {
    throw new XlsxError(
      'INPUT_TOO_LARGE',
      `.xlsx input is ${inputBytes.byteLength} bytes, exceeds cap ${maxInputBytes}`,
    )
  }
  // Inspect for macros BEFORE load (ExcelJS strips the VBA payload).
  const vbaDetected = xlsxContainsVbaProject(inputBytes)
  if (vbaDetected) {
    diagnostics.push(
      makeDiagnostic(
        'xlsx.vba_project_detected',
        'warn',
        'The source package embeds a VBA project (xl/vbaProject.bin). Macros are NOT imported or preserved — verify the file came from a trusted source.',
      ),
    )
  }
  const wb = new ExcelJS.Workbook()
  const buffer =
    input instanceof Uint8Array ? input.buffer.slice(input.byteOffset, input.byteOffset + input.byteLength) : input
  try {
    await wb.xlsx.load(buffer as ArrayBuffer)
  } catch (err) {
    throw new XlsxError(
      'INVALID_XLSX',
      `Not a readable .xlsx package: ${err instanceof Error ? err.message : String(err)}`,
    )
  }
  const createdAt = options.createdAt ?? new Date().toISOString()
  const ctx: WorksheetImportContext = {
    createdAt,
    diagnostics,
    cellBudget: { used: 0, max: options.maxCells ?? MAX_XLSX_CELLS },
  }
  // Worksheets in their declared order.
  const sheets = wb.worksheets.map((ws, index) => importWorksheet(ws, index, ctx))

  // Surface workbook-level diagnostics for capabilities we drop wholesale.
  emitWorkbookLevelDiagnostics(wb, diagnostics, vbaDetected)

  const importedNames = importDefinedNames(wb, sheets, diagnostics)

  const workbook = createWorkbook({
    id: options.workbookId ?? randomId('xlsx'),
    name: options.workbookName ?? (wb.creator || 'Imported XLSX'),
    createdAt,
    initialSheetId: sheets[0]?.id ?? randomId('xlsx'),
    initialSheetName: sheets[0]?.name ?? 'Sheet1',
  })
  // Replace the placeholder sheet with the imported ones
  workbook.sheets = sheets
  workbook.namedRanges = importedNames
  return { workbook, diagnostics }
}

type WorksheetImportContext = {
  createdAt: string
  diagnostics: ImportDiagnostic[]
  /** Populated cells imported so far, across all worksheets, against the cap. */
  cellBudget: { used: number; max: number }
}

/** One worksheet → one model sheet: cells, sizing, hidden flags, frozen panes, protection. */
function importWorksheet(ws: ExcelJS.Worksheet, index: number, ctx: WorksheetImportContext): Sheet {
  const sheetId = randomId('xlsx')
  const sheet: Sheet = {
    id: sheetId,
    name: ws.name || `Sheet${index + 1}`,
    index,
    // Use the worksheet's actual dimensions when available; fall back to
    // generous defaults so subsequent writes don't trip the bounds checks.
    rowCount: Math.max(ws.rowCount || 0, DEFAULT_ROW_COUNT),
    columnCount: Math.max(ws.columnCount || 0, DEFAULT_COLUMN_COUNT),
    ...createEmptySheetSizing(),
    cells: new Map(),
    protectedRanges: [],
  }

  ws.eachRow({ includeEmpty: false }, (row, rowIndex) => {
    row.eachCell({ includeEmpty: false }, (cell, colIndex) => {
      const row0 = rowIndex - 1 // ExcelJS is 1-indexed; our model is 0-indexed
      const col0 = colIndex - 1
      ctx.cellBudget.used += 1
      if (ctx.cellBudget.used > ctx.cellBudget.max) {
        throw new XlsxError('TOO_MANY_CELLS', `.xlsx exceeds the ${ctx.cellBudget.max}-cell import cap`)
      }
      const { computedValue, formula, didConvert } = convertExcelCellValue(cell.value, {
        sheetId,
        sheetName: sheet.name,
        row: row0,
        column: col0,
      })
      if (computedValue.kind === 'blank' && formula === null) return

      const numberFormat = readNumberFormat(cell)
      if (numberFormat && cell.style?.numFmt && !isSupportedNumFmt(numberFormat)) {
        ctx.diagnostics.push(
          makeDiagnostic(
            'xlsx.unsupported_number_format',
            'info',
            `Number format "${numberFormat}" is preserved as-is but may not render identically`,
            { sheetId, sheetName: sheet.name, row: row0, column: col0 },
          ),
        )
      }

      const cellRecord: Cell = {
        rawValue: formula ?? rawValueFromComputed(computedValue),
        formula,
        computedValue,
        displayValue: deriveDisplayValue(computedValue),
        valueType: computedValue.kind,
        styleId: null,
        style: readCellStyle(cell),
        numberFormat,
        error: computedValue.kind === 'error' ? computedValue.code : null,
        updatedAt: ctx.createdAt,
      }
      setCell(sheet, { row: row0, column: col0 }, cellRecord)

      // Surface non-fatal flags discovered during conversion
      if (didConvert.length > 0) {
        for (const d of didConvert) ctx.diagnostics.push(d)
      }
    })
  })

  // Per-row height/hidden flags (ExcelJS heights are points; model is px).
  // Read from the worksheet row models rather than eachRow/rowCount: a row
  // can carry height/hidden properties without holding any cell value, and
  // value-based iteration skips those.
  for (const rowModel of worksheetInternals(ws).rows) {
    if (typeof rowModel.number !== 'number') continue
    const rowIndex0 = rowModel.number - 1
    if (rowIndex0 < 0 || rowIndex0 >= sheet.rowCount) continue
    if (typeof rowModel.height === 'number' && Number.isFinite(rowModel.height)) {
      sheet.rowHeights.set(rowIndex0, clampPx(pointsToPx(rowModel.height), MIN_ROW_HEIGHT_PX, MAX_ROW_HEIGHT_PX))
    }
    if (rowModel.hidden === true) sheet.hiddenRows.add(rowIndex0)
  }

  // Per-column width/hidden flags (ExcelJS widths are char units; model is px).
  ws.columns?.forEach((col, colIdx) => {
    if (!col) return
    if (typeof col.width === 'number' && Number.isFinite(col.width)) {
      sheet.columnWidths.set(colIdx, clampPx(charsToPx(col.width), MIN_COLUMN_WIDTH_PX, MAX_COLUMN_WIDTH_PX))
    }
    if (col.hidden === true) sheet.hiddenColumns.add(colIdx)
  })

  // Frozen panes from the first sheet view.
  const view = ws.views?.[0]
  if (view && view.state === 'frozen') {
    sheet.frozenRows = Math.min(Math.max(view.ySplit ?? 0, 0), sheet.rowCount - 1)
    sheet.frozenColumns = Math.min(Math.max(view.xSplit ?? 0, 0), sheet.columnCount - 1)
  }

  // The snapshot validator rejects an all-hidden axis; drop the flags
  // rather than fail the import (diagnosed as a best-effort conversion).
  if (sheet.hiddenRows.size >= sheet.rowCount) sheet.hiddenRows.clear()
  if (sheet.hiddenColumns.size >= sheet.columnCount) sheet.hiddenColumns.clear()

  importSheetProtection(ws, sheet, ctx.diagnostics)

  // Merged cells are not in the model — surface
  // every dropped merge, never silently.
  const merges = worksheetInternals(ws).merges
  if (merges.length > 0) {
    ctx.diagnostics.push(
      makeDiagnostic(
        'xlsx.merged_cells_dropped',
        'warn',
        `Sheet "${sheet.name}" has ${merges.length} merged range(s) (${merges.slice(0, 5).join(', ')}${merges.length > 5 ? ', …' : ''}); merges are not imported — cells keep their top-left values.`,
        { sheetId: sheet.id, sheetName: sheet.name },
      ),
    )
  }

  return sheet
}

/**
 * Serialise a Workbook to a `.xlsx` byte stream.
 */
export async function workbookToXlsx(workbook: Workbook, options: WorkbookToXlsxOptions = {}): Promise<Uint8Array> {
  const wb = new ExcelJS.Workbook()
  wb.creator = options.creator ?? GENERATOR_CREATOR
  wb.created = new Date()

  for (const sheet of workbook.sheets.slice().sort((a, b) => a.index - b.index)) {
    const ws = wb.addWorksheet(sheet.name)
    for (const [key, cell] of sheet.cells) {
      const [r, c] = key.split(':').map(Number)
      const xlCell = ws.getCell(r + 1, c + 1)
      writeCellToExcel(xlCell, cell)
    }
    for (const [index, px] of sheet.columnWidths) {
      ws.getColumn(index + 1).width = pxToChars(px)
    }
    for (const index of sheet.hiddenColumns) {
      ws.getColumn(index + 1).hidden = true
    }
    for (const [index, px] of sheet.rowHeights) {
      ws.getRow(index + 1).height = pxToPoints(px)
    }
    const populatedRows = new Set<number>()
    for (const key of sheet.cells.keys()) {
      populatedRows.add(Number(key.split(':')[0]))
    }
    for (const index of sheet.hiddenRows) {
      const row = ws.getRow(index + 1)
      row.hidden = true
      // ExcelJS drops rows that carry only a hidden flag — anchor empty
      // hidden rows with the default height so the flag serialises.
      if (!populatedRows.has(index) && !sheet.rowHeights.has(index)) {
        row.height = pxToPoints(DEFAULT_ROW_HEIGHT_PX)
      }
    }
    if (sheet.frozenRows > 0 || sheet.frozenColumns > 0) {
      ws.views = [{ state: 'frozen', xSplit: sheet.frozenColumns, ySplit: sheet.frozenRows }]
    }
    exportSheetProtection(ws, sheet)
  }

  for (const named of workbook.namedRanges) {
    if (named.range === null) continue
    const sheet = workbook.sheets.find((s) => s.id === named.sheetId)
    if (!sheet) continue
    const ref = `'${sheet.name.replace(/'/g, "''")}'!${spanToAbsoluteA1(named.range)}`
    wb.definedNames.add(ref, named.name)
  }

  const arrayBuffer = await wb.xlsx.writeBuffer()
  return new Uint8Array(arrayBuffer)
}

// ── Protection + defined-name mapping ──

/**
 * Map ExcelJS sheet protection to the model: xlsx protection is a sheet-level
 * flag with per-cell `locked` (default true). When the sheet is protected we
 * emit one whole-sheet locked range plus an input range per populated cell
 * with `locked: false`. Approximate by design — surfaced via diagnostics.
 */
function importSheetProtection(ws: ExcelJS.Worksheet, sheet: Sheet, diagnostics: ImportDiagnostic[]): void {
  const protection = (ws as unknown as { sheetProtection?: { sheet?: boolean } }).sheetProtection
  if (!protection || protection.sheet !== true) return
  const ranges: ProtectedRange[] = [
    {
      id: `xlsx-locked-${sheet.id}`,
      name: 'Imported sheet protection',
      kind: 'locked',
      startRow: 0,
      endRow: sheet.rowCount - 1,
      startColumn: 0,
      endColumn: sheet.columnCount - 1,
    },
  ]
  let overflowed = false
  ws.eachRow({ includeEmpty: false }, (row, rowIndex) => {
    row.eachCell({ includeEmpty: false }, (cell, colIndex) => {
      if (cell.protection?.locked !== false) return
      if (ranges.length >= MAX_PROTECTED_RANGES_PER_SHEET) {
        overflowed = true
        return
      }
      ranges.push({
        id: `xlsx-input-${sheet.id}-${rowIndex - 1}-${colIndex - 1}`,
        name: null,
        kind: 'input',
        startRow: rowIndex - 1,
        endRow: rowIndex - 1,
        startColumn: colIndex - 1,
        endColumn: colIndex - 1,
      })
    })
  })
  sheet.protectedRanges = ranges
  diagnostics.push(
    makeDiagnostic(
      'xlsx.sheet_protection_imported',
      'info',
      `Sheet protection on "${sheet.name}" imported as a locked sheet with ${ranges.length - 1} unlocked input cell(s). Password protection is not preserved.`,
      { sheetId: sheet.id, sheetName: sheet.name },
    ),
  )
  if (overflowed) {
    diagnostics.push(
      makeDiagnostic(
        'xlsx.sheet_protection_input_overflow',
        'warn',
        `Sheet "${sheet.name}" has more unlocked cells than the model's ${MAX_PROTECTED_RANGES_PER_SHEET}-range cap; remaining unlocked cells imported as locked.`,
        { sheetId: sheet.id, sheetName: sheet.name },
      ),
    )
  }
}

/**
 * Reverse mapping: any locked range → protect the sheet and mark cells the
 * model leaves editable (`input` holes or cells outside every locked range)
 * as `locked: false`. Only populated cells can carry the flag — empty
 * editable cells are not representable per-cell in xlsx.
 */
function exportSheetProtection(ws: ExcelJS.Worksheet, sheet: Sheet): void {
  if (!sheet.protectedRanges.some((r) => r.kind === 'locked')) return
  ;(ws as unknown as { sheetProtection: Record<string, unknown> }).sheetProtection = {
    sheet: true,
    formatCells: false,
    formatColumns: false,
    formatRows: false,
    insertRows: false,
    insertColumns: false,
    deleteRows: false,
    deleteColumns: false,
    sort: false,
    autoFilter: false,
  }
  for (const [key] of sheet.cells) {
    const [r, c] = key.split(':').map(Number)
    if (!isCellProtected(sheet, r, c)) {
      const xlCell = ws.getCell(r + 1, c + 1)
      xlCell.protection = { locked: false }
    }
  }
}

const ABS_SPAN_RE = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i

function spanToAbsoluteA1(span: { startRow: number; endRow: number; startColumn: number; endColumn: number }): string {
  const start = `$${columnIndexToLabel(span.startColumn)}$${span.startRow + 1}`
  const end = `$${columnIndexToLabel(span.endColumn)}$${span.endRow + 1}`
  return start === end ? start : `${start}:${end}`
}

/**
 * Import workbook defined names as model named ranges. Only single-area,
 * same-workbook, span-shaped refs are representable; everything else is
 * dropped with a diagnostic.
 */
function importDefinedNames(wb: ExcelJS.Workbook, sheets: Sheet[], diagnostics: ImportDiagnostic[]): NamedRange[] {
  const model = (wb.definedNames as unknown as { model?: Array<{ name: string; ranges: string[] }> })?.model ?? []
  const out: NamedRange[] = []
  const seen = new Set<string>()
  for (const entry of model) {
    const drop = (reason: string): void => {
      diagnostics.push(
        makeDiagnostic('xlsx.defined_name_dropped', 'warn', `Defined name "${entry.name}" not imported: ${reason}`),
      )
    }
    if (!isValidNamedRangeName(entry.name)) {
      drop('name is not representable (must start with a letter/_ and not look like a cell reference)')
      continue
    }
    if (seen.has(entry.name.toUpperCase())) {
      drop('duplicate name (case-insensitive)')
      continue
    }
    if (!Array.isArray(entry.ranges) || entry.ranges.length !== 1) {
      drop('multi-area or empty reference')
      continue
    }
    const parsed = parseDefinedNameRef(entry.ranges[0], sheets)
    if (!parsed) {
      drop(`reference "${entry.ranges[0]}" is not a single-sheet span`)
      continue
    }
    if (out.length >= MAX_NAMED_RANGES_PER_WORKBOOK) {
      drop(`workbook cap of ${MAX_NAMED_RANGES_PER_WORKBOOK} named ranges reached`)
      continue
    }
    seen.add(entry.name.toUpperCase())
    out.push({ name: entry.name, sheetId: parsed.sheetId, range: parsed.range })
  }
  return out
}

function parseDefinedNameRef(
  ref: string,
  sheets: Sheet[],
): { sheetId: string; range: { startRow: number; endRow: number; startColumn: number; endColumn: number } } | null {
  const { sheetName, body } = splitSheetReference(ref)
  if (sheetName === null) return null
  const sheet = sheets.find((s) => s.name === sheetName)
  if (!sheet) return null
  const m = ABS_SPAN_RE.exec(body)
  if (!m) return null
  const startColumn = columnLabelToIndex(m[1])
  const startRow = Number.parseInt(m[2], 10) - 1
  const endColumn = m[3] ? columnLabelToIndex(m[3]) : startColumn
  const endRow = m[4] ? Number.parseInt(m[4], 10) - 1 : startRow
  if (startRow < 0 || startColumn < 0) return null
  const range = {
    startRow: Math.min(startRow, endRow),
    endRow: Math.min(Math.max(startRow, endRow), sheet.rowCount - 1),
    startColumn: Math.min(startColumn, endColumn),
    endColumn: Math.min(Math.max(startColumn, endColumn), sheet.columnCount - 1),
  }
  return { sheetId: sheet.id, range }
}

// ── ExcelJS internals ──

/**
 * The few ExcelJS 4.4.0 fields read here that its typed API does not
 * expose: row models (heights and hidden flags of rows without values),
 * merge ranges, charts, conditional formats and pivot tables. Every read is
 * guarded, so a future ExcelJS that renames one only loses that diagnostic
 * or flag; it cannot fail an import. Re-check these names when upgrading
 * ExcelJS.
 */
function worksheetInternals(ws: ExcelJS.Worksheet): {
  rows: Array<{ number?: number; height?: number; hidden?: boolean }>
  merges: string[]
  charts: unknown[]
  conditionalFormattings: unknown[]
} {
  const model = ws.model as { rows?: unknown; merges?: unknown } | undefined
  const raw = ws as unknown as { _charts?: unknown; conditionalFormattings?: unknown }
  return {
    rows: Array.isArray(model?.rows)
      ? (model.rows as Array<{ number?: number; height?: number; hidden?: boolean }>)
      : [],
    merges: Array.isArray(model?.merges) ? (model.merges as string[]) : [],
    charts: Array.isArray(raw._charts) ? raw._charts : [],
    conditionalFormattings: Array.isArray(raw.conditionalFormattings) ? raw.conditionalFormattings : [],
  }
}

function workbookInternals(wb: ExcelJS.Workbook): { pivotTables: unknown[] } {
  const model = wb.model as unknown as { pivotTables?: unknown }
  return { pivotTables: Array.isArray(model?.pivotTables) ? model.pivotTables : [] }
}

// ── Helpers ────────────────────────────────────────────────────────────

// Excel column widths are "character units" of the default font; row heights
// are points. The conversions below are the conventional approximations
// (1 char ≈ 7px + 5px padding; 1pt = 4/3 px) — exact fidelity is not possible
// because Excel's unit depends on the workbook's default font metrics.
function charsToPx(chars: number): number {
  return Math.round(chars * 7 + 5)
}

function pxToChars(px: number): number {
  return Math.max(0, (px - 5) / 7)
}

function pointsToPx(points: number): number {
  return Math.round((points * 4) / 3)
}

function pxToPoints(px: number): number {
  return (px * 3) / 4
}

function clampPx(px: number, min: number, max: number): number {
  return Math.min(max, Math.max(min, px))
}

function convertExcelCellValue(
  value: ExcelJS.CellValue,
  location: { sheetId: string; sheetName: string; row: number; column: number },
): { computedValue: CellValue; formula: string | null; didConvert: ImportDiagnostic[] } {
  const didConvert: ImportDiagnostic[] = []

  if (value == null) {
    return { computedValue: { kind: 'blank' }, formula: null, didConvert }
  }
  if (typeof value === 'number') {
    return Number.isFinite(value)
      ? { computedValue: { kind: 'number', value }, formula: null, didConvert }
      : { computedValue: { kind: 'error', code: '#NUM!' }, formula: null, didConvert }
  }
  if (typeof value === 'string') {
    return { computedValue: { kind: 'string', value }, formula: null, didConvert }
  }
  if (typeof value === 'boolean') {
    return { computedValue: { kind: 'boolean', value }, formula: null, didConvert }
  }
  if (value instanceof Date) {
    didConvert.push(
      makeDiagnostic(
        'xlsx.date_converted',
        'info',
        'Date value converted to ISO string (the cell model has no date kind)',
        location,
      ),
    )
    return {
      computedValue: { kind: 'string', value: value.toISOString() },
      formula: null,
      didConvert,
    }
  }
  if (typeof value === 'object') {
    // Formula: { formula, result }
    if ('formula' in value && typeof (value as { formula: unknown }).formula === 'string') {
      const formulaObj = value as { formula: string; result?: unknown }
      const formulaText = formulaObj.formula.startsWith('=') ? formulaObj.formula : `=${formulaObj.formula}`
      const result = formulaObj.result
      if (result === undefined || result === null) {
        didConvert.push(
          makeDiagnostic(
            'xlsx.formula_no_cached_result',
            'warn',
            'Formula cell has no cached result; computed value defaults to blank pending re-evaluation',
            location,
          ),
        )
        return { computedValue: { kind: 'blank' }, formula: formulaText, didConvert }
      }
      const inner = convertExcelCellValue(result as ExcelJS.CellValue, location)
      // Don't re-emit diagnostics from the inner conversion of the result
      return { computedValue: inner.computedValue, formula: formulaText, didConvert }
    }
    // Error: { error: '#REF!' }
    if ('error' in value && typeof (value as { error: unknown }).error === 'string') {
      const code = (value as { error: string }).error
      return {
        computedValue: { kind: 'error', code: mapExcelErrorCode(code) },
        formula: null,
        didConvert,
      }
    }
    // Hyperlink: { hyperlink, text } — strip URL, keep text
    if ('hyperlink' in value && 'text' in value) {
      const obj = value as { hyperlink: string; text: string }
      didConvert.push(
        makeDiagnostic(
          'xlsx.hyperlink_url_dropped',
          'warn',
          `Hyperlink URL "${obj.hyperlink}" dropped; cell value is the display text only`,
          location,
        ),
      )
      return { computedValue: { kind: 'string', value: obj.text }, formula: null, didConvert }
    }
    // Rich text: { richText: [{text, font}] } — flatten to plain string
    if ('richText' in value && Array.isArray((value as { richText: unknown }).richText)) {
      const richArr = (value as { richText: Array<{ text?: string }> }).richText
      const text = richArr.map((part) => part.text ?? '').join('')
      didConvert.push(
        makeDiagnostic(
          'xlsx.rich_text_flattened',
          'info',
          'Rich-text formatting dropped; cell value is the concatenated plain text',
          location,
        ),
      )
      return { computedValue: { kind: 'string', value: text }, formula: null, didConvert }
    }
    // SharedString: { sharedString: 'idx' } — ExcelJS resolves these; fallback
    if ('text' in value && typeof (value as { text: unknown }).text === 'string') {
      return {
        computedValue: { kind: 'string', value: (value as { text: string }).text },
        formula: null,
        didConvert,
      }
    }
  }
  // Anything else: coerce via parseRawValue on the string form
  const fallback = parseRawValue(String(value))
  didConvert.push(
    makeDiagnostic(
      'xlsx.unknown_cell_variant',
      'warn',
      `Unknown ExcelJS cell variant; coerced via raw-string parsing`,
      location,
    ),
  )
  return { computedValue: fallback, formula: null, didConvert }
}

function emitWorkbookLevelDiagnostics(
  wb: ExcelJS.Workbook,
  diagnostics: ImportDiagnostic[],
  vbaDetected: boolean,
): void {
  // Only an .xlsm-style package can carry macros, and the byte scan above
  // already reports that case as xlsx.vba_project_detected. This note is
  // for the remaining case: the scan found nothing, but a host may still
  // want to tell users that macros would not have survived.
  if (!vbaDetected) {
    diagnostics.push(
      makeDiagnostic(
        'xlsx.macros_unsupported',
        'info',
        'VBA macros are not imported and not written on export; none were found in this package.',
      ),
    )
  }

  const pivotTables = workbookInternals(wb).pivotTables
  if (pivotTables.length > 0) {
    diagnostics.push(
      makeDiagnostic(
        'xlsx.pivot_tables_dropped',
        'warn',
        `Pivot tables (${pivotTables.length}) detected in source; not imported.`,
      ),
    )
  }
  for (const ws of wb.worksheets) {
    const { charts, conditionalFormattings } = worksheetInternals(ws)
    if (charts.length > 0) {
      diagnostics.push(
        makeDiagnostic('xlsx.charts_dropped', 'warn', `Charts (${charts.length}) on sheet "${ws.name}" not imported.`, {
          sheetName: ws.name,
        }),
      )
    }
    if (conditionalFormattings.length > 0) {
      diagnostics.push(
        makeDiagnostic(
          'xlsx.conditional_formats_dropped',
          'warn',
          `Conditional formats on sheet "${ws.name}" not imported.`,
          { sheetName: ws.name },
        ),
      )
    }
  }
}

function readNumberFormat(cell: ExcelJS.Cell): string | null {
  const numFmt = cell.numFmt ?? cell.style?.numFmt
  if (!numFmt || typeof numFmt !== 'string' || numFmt === 'General') return null
  return numFmt
}

const SUPPORTED_NUMFMT_PATTERNS = [
  /^0+(\.0+)?%?$/, // 0, 00, 0.00, 0.00%
  /^#,##0(\.0+)?$/, // #,##0 / #,##0.00
  /^\$#,##0(\.0+)?$/, // $#,##0 / $#,##0.00
  /^yyyy[/-]mm[/-]dd( hh:mm:ss)?$/i,
  /^dd[/-]mm[/-]yyyy$/i,
  /^@$/,
  /^general$/i,
]

function isSupportedNumFmt(numFmt: string): boolean {
  return SUPPORTED_NUMFMT_PATTERNS.some((p) => p.test(numFmt))
}

function rawValueFromComputed(value: CellValue): string | null {
  switch (value.kind) {
    case 'blank':
      return null
    case 'number':
      return String(value.value)
    case 'string':
      return value.value
    case 'boolean':
      return value.value ? 'TRUE' : 'FALSE'
    case 'error':
      return value.code
  }
}

/**
 * ExcelJS error codes follow Excel's set (#DIV/0!, #VALUE!, #REF!, #NAME?,
 * #N/A, #NUM!, #NULL!). Codes the cell model has are kept; anything else
 * (#NULL!, #SPILL!, …) becomes #VALUE!.
 */
function mapExcelErrorCode(code: string): CellErrorCode {
  return CELL_ERROR_CODES.find((known) => known === code) ?? '#VALUE!'
}

const DATE_NUMBER_FORMATS = new Set(['yyyy-mm-dd', 'yyyy-mm-dd hh:mm:ss'])
const ISO_DATE_RE = /^\d{4}-\d{2}-\d{2}(?:[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/

function writeCellToExcel(xlCell: ExcelJS.Cell, cell: Cell): void {
  if (cell.formula) {
    const formulaText = cell.formula.startsWith('=') ? cell.formula.slice(1) : cell.formula
    const resultValue = cellValueToExcelLiteral(cell.computedValue)
    xlCell.value = { formula: formulaText, result: resultValue ?? undefined } as ExcelJS.CellValue
  } else {
    const literal = cellValueToExcelLiteral(cell.computedValue)
    // Typed-date export: a date-formatted ISO string
    // exports as a real Excel date (numeric serial + numFmt) instead of
    // text, so Excel shows a date, not a string.
    if (
      typeof literal === 'string' &&
      cell.numberFormat &&
      DATE_NUMBER_FORMATS.has(cell.numberFormat) &&
      ISO_DATE_RE.test(literal)
    ) {
      const parsed = new Date(literal.includes('T') || literal.includes(' ') ? literal : `${literal}T00:00:00Z`)
      xlCell.value = Number.isNaN(parsed.getTime()) ? literal : parsed
    } else {
      xlCell.value = literal
    }
  }
  if (cell.numberFormat) {
    xlCell.numFmt = cell.numberFormat
  }
  if (cell.style) {
    const s = cell.style
    if (s.bold || s.italic || s.underline || s.fontSize || s.textColor) {
      xlCell.font = {
        ...(s.bold ? { bold: true } : {}),
        ...(s.italic ? { italic: true } : {}),
        ...(s.underline ? { underline: true } : {}),
        // Excel font sizes are points; model is px (4px = 3pt).
        ...(s.fontSize ? { size: Math.round((s.fontSize * 3) / 4) } : {}),
        ...(s.textColor ? { color: { argb: `FF${s.textColor.slice(1).toUpperCase()}` } } : {}),
      }
    }
    if (s.fillColor) {
      xlCell.fill = {
        type: 'pattern',
        pattern: 'solid',
        fgColor: { argb: `FF${s.fillColor.slice(1).toUpperCase()}` },
      }
    }
    if (s.align) {
      xlCell.alignment = { horizontal: s.align }
    }
  }
}

function argbToHex(argb: string | undefined): string | undefined {
  if (!argb || argb.length < 6) return undefined
  const rgb = argb.slice(-6)
  return /^[0-9a-fA-F]{6}$/.test(rgb) ? `#${rgb.toLowerCase()}` : undefined
}

/** Map ExcelJS cell font/fill/alignment to the model's CellStyle; null when unstyled. */
function readCellStyle(cell: ExcelJS.Cell): CellStyle | null {
  const style: CellStyle = {}
  const font = cell.font
  if (font) {
    if (font.bold === true) style.bold = true
    if (font.italic === true) style.italic = true
    if (font.underline === true || typeof font.underline === 'string') style.underline = true
    if (typeof font.size === 'number' && Number.isFinite(font.size)) {
      // Excel font sizes are points; model is px (3pt = 4px), clamped.
      style.fontSize = Math.min(MAX_FONT_SIZE_PX, Math.max(MIN_FONT_SIZE_PX, Math.round((font.size * 4) / 3)))
    }
    const textColor = argbToHex(font.color?.argb)
    if (textColor) style.textColor = textColor
  }
  const fill = cell.fill
  if (fill && fill.type === 'pattern' && fill.pattern === 'solid') {
    const fillColor = argbToHex(fill.fgColor?.argb)
    if (fillColor) style.fillColor = fillColor
  }
  const horizontal = cell.alignment?.horizontal
  if (horizontal === 'left' || horizontal === 'center' || horizontal === 'right') {
    style.align = horizontal
  }
  return Object.keys(style).length > 0 ? style : null
}

function cellValueToExcelLiteral(value: CellValue): ExcelJS.CellValue | null {
  switch (value.kind) {
    case 'blank':
      return null
    case 'number':
      return Number.isFinite(value.value) ? value.value : null
    case 'string':
      return value.value
    case 'boolean':
      return value.value
    case 'error':
      return { error: value.code } as ExcelJS.CellErrorValue
  }
}
