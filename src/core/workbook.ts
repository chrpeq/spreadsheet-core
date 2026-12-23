import type { CellAddress } from './address.js'

export type CellValueType = 'number' | 'string' | 'boolean' | 'blank' | 'error'

export type CellErrorCode = '#DIV/0!' | '#VALUE!' | '#REF!' | '#NAME?' | '#N/A' | '#NUM!' | '#CYCLE!'

export type CellValue =
  | { kind: 'blank' }
  | { kind: 'number'; value: number }
  | { kind: 'string'; value: string }
  | { kind: 'boolean'; value: boolean }
  | { kind: 'error'; code: CellErrorCode; detail?: string }

/**
 * Rich cell style. All fields optional — absent = inherit default.
 * Colours are `#rrggbb`. Distinct from `numberFormat`, which drives value
 * rendering; style drives visual presentation.
 */
export type CellStyle = {
  bold?: boolean
  italic?: boolean
  underline?: boolean
  /** Font size in px, 6–72. */
  fontSize?: number
  textColor?: string
  fillColor?: string
  align?: 'left' | 'center' | 'right'
}

export const CELL_STYLE_ALIGNMENTS = ['left', 'center', 'right'] as const
export const MIN_FONT_SIZE_PX = 6
export const MAX_FONT_SIZE_PX = 72
const HEX_COLOR_RE = /^#[0-9a-fA-F]{6}$/

const CELL_STYLE_KEYS = new Set(['bold', 'italic', 'underline', 'fontSize', 'textColor', 'fillColor', 'align'])

/** numberFormat fields must be a string or null wherever payloads carry them. */
export function assertNumberFormat(label: string, value: unknown): asserts value is string | null | undefined {
  if (value !== undefined && value !== null && typeof value !== 'string') {
    throw new WorkbookError(`${label} must be a string or null, got ${typeof value}`)
  }
}

/** rawValue / formula / styleId fields: a string or null, never undefined. */
export function assertStringOrNull(label: string, value: unknown): asserts value is string | null {
  if (value !== null && typeof value !== 'string') {
    throw new WorkbookError(`${label} must be a string or null, got ${typeof value}`)
  }
}

/** Identifiers and names stored in the model must be non-empty strings. */
export function assertNonEmptyString(label: string, value: unknown): asserts value is string {
  if (typeof value !== 'string' || value.length === 0) {
    throw new WorkbookError(
      `${label} must be a non-empty string, got ${typeof value === 'string' ? '""' : typeof value}`,
    )
  }
}

export function assertCellStyle(label: string, style: unknown): asserts style is CellStyle {
  if (typeof style !== 'object' || style === null) {
    throw new WorkbookError(`${label} must be an object, got ${String(style)}`)
  }
  const s = style as Record<string, unknown>
  // Strict whitelist: style objects persist into host storage, snapshots and
  // .xwbk packages — unknown keys would smuggle arbitrary JSON into durable
  // workbook state.
  for (const key of Object.keys(s)) {
    if (!CELL_STYLE_KEYS.has(key)) {
      throw new WorkbookError(`${label} has unknown key "${key}"`)
    }
  }
  for (const flag of ['bold', 'italic', 'underline'] as const) {
    if (s[flag] !== undefined && typeof s[flag] !== 'boolean') {
      throw new WorkbookError(`${label}.${flag} must be a boolean, got ${String(s[flag])}`)
    }
  }
  if (s.fontSize !== undefined) {
    if (
      typeof s.fontSize !== 'number' ||
      !Number.isInteger(s.fontSize) ||
      s.fontSize < MIN_FONT_SIZE_PX ||
      s.fontSize > MAX_FONT_SIZE_PX
    ) {
      throw new WorkbookError(
        `${label}.fontSize must be an integer within ${MIN_FONT_SIZE_PX}..${MAX_FONT_SIZE_PX}, got ${String(s.fontSize)}`,
      )
    }
  }
  for (const colorKey of ['textColor', 'fillColor'] as const) {
    if (s[colorKey] !== undefined && (typeof s[colorKey] !== 'string' || !HEX_COLOR_RE.test(s[colorKey] as string))) {
      throw new WorkbookError(`${label}.${colorKey} must be a #rrggbb string, got ${String(s[colorKey])}`)
    }
  }
  if (s.align !== undefined && !CELL_STYLE_ALIGNMENTS.includes(s.align as (typeof CELL_STYLE_ALIGNMENTS)[number])) {
    throw new WorkbookError(`${label}.align must be one of ${CELL_STYLE_ALIGNMENTS.join('|')}, got ${String(s.align)}`)
  }
}

/**
 * Cell/range protection. A `locked` range forbids cell writes and structural
 * edits for actors the host does not let bypass protection; an
 * `input` range punches an editable hole inside locked regions (Excel's
 * "unlocked cells on a protected sheet"). A cell is write-protected iff it
 * intersects ≥1 locked range and 0 input ranges. Coordinates are inclusive
 * and 0-based. Enforcement belongs to the host at op append — never inside core
 * apply, so historical ops replay unconditionally (replay determinism).
 */
export type ProtectedRange = {
  id: string
  name: string | null
  kind: 'locked' | 'input'
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

const PROTECTED_RANGE_KEYS = new Set(['id', 'name', 'kind', 'startRow', 'endRow', 'startColumn', 'endColumn'])
export const MAX_PROTECTED_RANGES_PER_SHEET = 200

export function assertProtectedRanges(label: string, value: unknown): asserts value is ProtectedRange[] {
  if (!Array.isArray(value)) {
    throw new WorkbookError(`${label} must be an array, got ${typeof value}`)
  }
  if (value.length > MAX_PROTECTED_RANGES_PER_SHEET) {
    throw new WorkbookError(`${label} exceeds ${MAX_PROTECTED_RANGES_PER_SHEET} ranges`)
  }
  const seenIds = new Set<string>()
  for (const entry of value) {
    if (typeof entry !== 'object' || entry === null) {
      throw new WorkbookError(`${label} entries must be objects`)
    }
    const r = entry as Record<string, unknown>
    for (const key of Object.keys(r)) {
      if (!PROTECTED_RANGE_KEYS.has(key)) {
        throw new WorkbookError(`${label} entry has unknown key "${key}"`)
      }
    }
    if (typeof r.id !== 'string' || r.id.length === 0 || r.id.length > 64) {
      throw new WorkbookError(`${label}.id must be a non-empty string (≤64 chars)`)
    }
    if (seenIds.has(r.id)) throw new WorkbookError(`${label} has duplicate id "${r.id}"`)
    seenIds.add(r.id)
    if (r.name !== null && (typeof r.name !== 'string' || r.name.length > 128)) {
      throw new WorkbookError(`${label}.name must be a string (≤128 chars) or null`)
    }
    if (r.kind !== 'locked' && r.kind !== 'input') {
      throw new WorkbookError(`${label}.kind must be 'locked' or 'input', got ${String(r.kind)}`)
    }
    for (const field of ['startRow', 'endRow', 'startColumn', 'endColumn'] as const) {
      if (typeof r[field] !== 'number' || !Number.isInteger(r[field]) || (r[field] as number) < 0) {
        throw new WorkbookError(`${label}.${field} must be a non-negative integer, got ${String(r[field])}`)
      }
    }
    if ((r.startRow as number) > (r.endRow as number) || (r.startColumn as number) > (r.endColumn as number)) {
      throw new WorkbookError(`${label} range start must not exceed end`)
    }
  }
}

function rangeContains(range: ProtectedRange, row: number, column: number): boolean {
  return row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn
}

/** A cell is write-protected iff inside ≥1 locked range and 0 input ranges. */
export function isCellProtected(sheet: Pick<Sheet, 'protectedRanges'>, row: number, column: number): boolean {
  let locked = false
  for (const range of sheet.protectedRanges) {
    if (!rangeContains(range, row, column)) continue
    if (range.kind === 'input') return false
    locked = true
  }
  return locked
}

/**
 * Workbook-scoped named range. `range: null`
 * means the underlying span was fully deleted — formulas referencing the name
 * evaluate to #REF! until the name is redefined or removed. Names are
 * case-insensitively unique per workbook and must not be cell-ref-shaped.
 */
export type NamedRange = {
  name: string
  sheetId: string
  range: { startRow: number; endRow: number; startColumn: number; endColumn: number } | null
}

export const NAMED_RANGE_NAME_RE = /^[A-Za-z_][A-Za-z0-9_.]{0,254}$/
const CELL_REF_SHAPED_RE = /^[A-Za-z]{1,3}[0-9]+$/
export const MAX_NAMED_RANGES_PER_WORKBOOK = 500

export function isValidNamedRangeName(name: string): boolean {
  if (!NAMED_RANGE_NAME_RE.test(name)) return false
  if (CELL_REF_SHAPED_RE.test(name)) return false
  const upper = name.toUpperCase()
  if (upper === 'TRUE' || upper === 'FALSE') return false
  return true
}

const NAMED_RANGE_KEYS = new Set(['name', 'sheetId', 'range'])
const NAMED_RANGE_SPAN_KEYS = new Set(['startRow', 'endRow', 'startColumn', 'endColumn'])

export function assertNamedRange(label: string, value: unknown): asserts value is NamedRange {
  if (typeof value !== 'object' || value === null) {
    throw new WorkbookError(`${label} must be an object, got ${typeof value}`)
  }
  const n = value as Record<string, unknown>
  for (const key of Object.keys(n)) {
    if (!NAMED_RANGE_KEYS.has(key)) {
      throw new WorkbookError(`${label} has unknown key "${key}"`)
    }
  }
  if (typeof n.name !== 'string' || !isValidNamedRangeName(n.name)) {
    throw new WorkbookError(
      `${label}.name must be a valid range name (letter/_ start, not cell-ref-shaped), got ${String(n.name)}`,
    )
  }
  if (typeof n.sheetId !== 'string' || n.sheetId.length === 0) {
    throw new WorkbookError(`${label}.sheetId must be a non-empty string`)
  }
  if (n.range !== null) {
    if (typeof n.range !== 'object' || n.range === null) {
      throw new WorkbookError(`${label}.range must be an object or null`)
    }
    const span = n.range as Record<string, unknown>
    for (const key of Object.keys(span)) {
      if (!NAMED_RANGE_SPAN_KEYS.has(key)) {
        throw new WorkbookError(`${label}.range has unknown key "${key}"`)
      }
    }
    for (const field of ['startRow', 'endRow', 'startColumn', 'endColumn'] as const) {
      if (typeof span[field] !== 'number' || !Number.isInteger(span[field]) || (span[field] as number) < 0) {
        throw new WorkbookError(`${label}.range.${field} must be a non-negative integer, got ${String(span[field])}`)
      }
    }
    if (
      (span.startRow as number) > (span.endRow as number) ||
      (span.startColumn as number) > (span.endColumn as number)
    ) {
      throw new WorkbookError(`${label}.range start must not exceed end`)
    }
  }
}

export function assertNamedRanges(label: string, value: unknown): asserts value is NamedRange[] {
  if (!Array.isArray(value)) {
    throw new WorkbookError(`${label} must be an array, got ${typeof value}`)
  }
  if (value.length > MAX_NAMED_RANGES_PER_WORKBOOK) {
    throw new WorkbookError(`${label} exceeds ${MAX_NAMED_RANGES_PER_WORKBOOK} entries`)
  }
  const seen = new Set<string>()
  for (const entry of value) {
    assertNamedRange(label, entry)
    const key = (entry as NamedRange).name.toUpperCase()
    if (seen.has(key))
      throw new WorkbookError(`${label} has duplicate name "${(entry as NamedRange).name}" (case-insensitive)`)
    seen.add(key)
  }
}

export function findNamedRange(workbook: Pick<Workbook, 'namedRanges'>, name: string): NamedRange | null {
  const upper = name.toUpperCase()
  return workbook.namedRanges.find((n) => n.name.toUpperCase() === upper) ?? null
}

/** Resolved named-range target in evaluator coordinates (sheet NAME, not id). */
export type NamedRangeSpan = {
  sheetName: string
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}

/**
 * Resolve a name for formula evaluation. `undefined` = unknown name (#NAME?);
 * `null` = the name exists but its span is gone (#REF!) — deleted range or
 * vanished sheet.
 */
export function resolveNamedRangeSpan(
  workbook: Pick<Workbook, 'namedRanges' | 'sheets'>,
  name: string,
): NamedRangeSpan | null | undefined {
  const named = findNamedRange(workbook, name)
  if (!named) return undefined
  if (named.range === null) return null
  const sheet = workbook.sheets.find((s) => s.id === named.sheetId)
  if (!sheet) return null
  return { sheetName: sheet.name, ...named.range }
}

export type Cell = {
  rawValue: string | null
  formula: string | null
  computedValue: CellValue
  displayValue: string | null
  valueType: CellValueType
  styleId: string | null
  /** Rich style payload. Null = unstyled. Coexists with legacy styleId. */
  style: CellStyle | null
  /**
   * Format string driving `displayValue` rendering. Null = `general` (default).
   * Supported format-string subset is defined in `format.ts`.
   */
  numberFormat: string | null
  error: CellErrorCode | null
  updatedAt: string
}

export type SheetMeta = {
  id: string
  name: string
  index: number
  rowCount: number
  columnCount: number
}

/**
 * Per-sheet sizing/visibility state. Maps/sets are sparse: absence
 * of an index means the default width/height applies and the row/column is
 * visible. Hidden is a flag, not a zero width — widths survive hide/unhide.
 */
export type SheetSizing = {
  columnWidths: Map<number, number>
  rowHeights: Map<number, number>
  hiddenRows: Set<number>
  hiddenColumns: Set<number>
  frozenRows: number
  frozenColumns: number
}

export type Sheet = SheetMeta &
  SheetSizing & {
    cells: Map<string, Cell>
    /** Protection state. Empty = unprotected sheet. */
    protectedRanges: ProtectedRange[]
  }

export function createEmptySheetSizing(): SheetSizing {
  return {
    columnWidths: new Map(),
    rowHeights: new Map(),
    hiddenRows: new Set(),
    hiddenColumns: new Set(),
    frozenRows: 0,
    frozenColumns: 0,
  }
}

export type WorkbookMeta = {
  id: string
  name: string
  formatVersion: string
  currentSequence: number
  createdAt: string
  updatedAt: string
}

export type Workbook = WorkbookMeta & {
  sheets: Sheet[]
  /** Named ranges, workbook-scoped (Excel semantics). */
  namedRanges: NamedRange[]
}

export const BLANK_CELL_VALUE: CellValue = Object.freeze({ kind: 'blank' as const })

export const DEFAULT_ROW_COUNT = 1000
export const DEFAULT_COLUMN_COUNT = 50
/**
 * Version of the in-memory workbook model, stamped on every new workbook
 * and carried in each snapshot's `formatVersion` field. It is a label for
 * hosts that store workbooks; nothing in the engine branches on it. Snapshot
 * compatibility is governed by the snapshot `schemaVersion` (currently 2) and
 * `.xwbk` packages by `XWBK_FORMAT_VERSION`.
 */
export const CURRENT_FORMAT_VERSION = '0.1.0'

export const DEFAULT_COLUMN_WIDTH_PX = 96
export const DEFAULT_ROW_HEIGHT_PX = 24
export const MIN_COLUMN_WIDTH_PX = 8
export const MAX_COLUMN_WIDTH_PX = 2000
export const MIN_ROW_HEIGHT_PX = 12
export const MAX_ROW_HEIGHT_PX = 600

export function cellKey(address: CellAddress): string {
  return `${address.row}:${address.column}`
}

export function createBlankCell(updatedAt: string): Cell {
  return {
    rawValue: null,
    formula: null,
    computedValue: BLANK_CELL_VALUE,
    displayValue: null,
    valueType: 'blank',
    styleId: null,
    style: null,
    numberFormat: null,
    error: null,
    updatedAt,
  }
}

export function createWorkbook(input: {
  id: string
  name: string
  createdAt: string
  initialSheetId: string
  initialSheetName?: string
}): Workbook {
  assertNonEmptyString('createWorkbook.id', input.id)
  assertNonEmptyString('createWorkbook.initialSheetId', input.initialSheetId)
  if (input.initialSheetName !== undefined)
    assertNonEmptyString('createWorkbook.initialSheetName', input.initialSheetName)
  const sheet: Sheet = {
    id: input.initialSheetId,
    name: input.initialSheetName ?? 'Sheet1',
    index: 0,
    rowCount: DEFAULT_ROW_COUNT,
    columnCount: DEFAULT_COLUMN_COUNT,
    ...createEmptySheetSizing(),
    cells: new Map(),
    protectedRanges: [],
  }
  return {
    id: input.id,
    name: input.name,
    formatVersion: CURRENT_FORMAT_VERSION,
    currentSequence: 0,
    createdAt: input.createdAt,
    updatedAt: input.createdAt,
    sheets: [sheet],
    namedRanges: [],
  }
}

export function getSheet(workbook: Workbook, sheetId: string): Sheet {
  const sheet = workbook.sheets.find((s) => s.id === sheetId)
  if (!sheet) throw new WorkbookError(`Sheet not found: ${sheetId}`)
  return sheet
}

export function findSheetByName(workbook: Workbook, name: string): Sheet | null {
  return workbook.sheets.find((s) => s.name === name) ?? null
}

export function getCell(sheet: Sheet, address: CellAddress): Cell | null {
  return sheet.cells.get(cellKey(address)) ?? null
}

export function setCell(sheet: Sheet, address: CellAddress, cell: Cell): void {
  assertCellAddress(address)
  sheet.cells.set(cellKey(address), cell)
}

export function clearCell(sheet: Sheet, address: CellAddress): void {
  assertCellAddress(address)
  sheet.cells.delete(cellKey(address))
}

export function assertCellAddress(address: CellAddress): void {
  if (!Number.isInteger(address.row) || address.row < 0 || !Number.isInteger(address.column) || address.column < 0) {
    throw new WorkbookError(`Invalid cell address: row=${address.row}, column=${address.column}`)
  }
}

export function assertNonNegativeInt(label: string, value: unknown): void {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 0) {
    throw new WorkbookError(`${label} must be a non-negative integer, got ${String(value)}`)
  }
}

export function assertPositiveInt(label: string, value: unknown): void {
  if (typeof value !== 'number' || !Number.isInteger(value) || value < 1) {
    throw new WorkbookError(`${label} must be a positive integer, got ${String(value)}`)
  }
}

export const CELL_ERROR_CODES: readonly CellErrorCode[] = [
  '#DIV/0!',
  '#VALUE!',
  '#REF!',
  '#NAME?',
  '#N/A',
  '#NUM!',
  '#CYCLE!',
] as const

export const CELL_VALUE_KINDS: ReadonlyArray<CellValue['kind']> = [
  'blank',
  'number',
  'string',
  'boolean',
  'error',
] as const

export function assertCellValue(label: string, value: unknown): asserts value is CellValue {
  if (typeof value !== 'object' || value === null) {
    throw new WorkbookError(`${label} must be an object, got ${String(value)}`)
  }
  const v = value as { kind?: unknown }
  if (typeof v.kind !== 'string' || !CELL_VALUE_KINDS.includes(v.kind as CellValue['kind'])) {
    throw new WorkbookError(`${label}.kind must be one of ${CELL_VALUE_KINDS.join('|')}, got ${String(v.kind)}`)
  }
  switch (v.kind as CellValue['kind']) {
    case 'blank':
      return
    case 'number': {
      const n = (value as { value?: unknown }).value
      if (typeof n !== 'number' || !Number.isFinite(n)) {
        throw new WorkbookError(`${label} value must be a finite number, got ${String(n)}`)
      }
      return
    }
    case 'string': {
      const s = (value as { value?: unknown }).value
      if (typeof s !== 'string') {
        throw new WorkbookError(`${label} value must be a string, got ${String(s)}`)
      }
      return
    }
    case 'boolean': {
      const b = (value as { value?: unknown }).value
      if (typeof b !== 'boolean') {
        throw new WorkbookError(`${label} value must be a boolean, got ${String(b)}`)
      }
      return
    }
    case 'error': {
      const code = (value as { code?: unknown }).code
      if (typeof code !== 'string' || !CELL_ERROR_CODES.includes(code as CellErrorCode)) {
        throw new WorkbookError(`${label} error code must be one of ${CELL_ERROR_CODES.join('|')}, got ${String(code)}`)
      }
      return
    }
  }
}

export function cellAddressFromKey(key: string): CellAddress {
  const [r, c] = key.split(':')
  return { row: Number.parseInt(r, 10), column: Number.parseInt(c, 10) }
}

export function deriveDisplayValue(value: CellValue): string | null {
  switch (value.kind) {
    case 'blank':
      return null
    case 'number':
      return Number.isFinite(value.value) ? String(value.value) : null
    case 'string':
      return value.value
    case 'boolean':
      return value.value ? 'TRUE' : 'FALSE'
    case 'error':
      return value.code
  }
}

export class WorkbookError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'WorkbookError'
  }
}

export function nextSheetIndex(workbook: Workbook): number {
  if (workbook.sheets.length === 0) return 0
  return Math.max(...workbook.sheets.map((s) => s.index)) + 1
}

export function reindexSheets(workbook: Workbook): void {
  workbook.sheets
    .slice()
    .sort((a, b) => a.index - b.index)
    .forEach((sheet, i) => {
      sheet.index = i
    })
}
