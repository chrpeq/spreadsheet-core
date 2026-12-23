import type { Cell, CellStyle, CellValue, NamedRange, ProtectedRange, Sheet, Workbook } from './workbook.js'
import {
  assertCellStyle,
  assertCellValue,
  assertNamedRanges,
  assertProtectedRanges,
  cellAddressFromKey,
  cellKey,
  MAX_COLUMN_WIDTH_PX,
  MAX_ROW_HEIGHT_PX,
  MIN_COLUMN_WIDTH_PX,
  MIN_ROW_HEIGHT_PX,
} from './workbook.js'

/** Kind string written into every snapshot by this version of the engine. */
export const WORKBOOK_SNAPSHOT_SCHEMA = 'spreadsheet-core.workbook' as const
/**
 * Snapshot layout version. Version 2 changed only the kind string; the body is
 * identical to version 1, so a version 1 snapshot is read without transformation.
 */
export const WORKBOOK_SNAPSHOT_SCHEMA_VERSION = 2 as const
/**
 * Kind string of version 1 snapshots, written while the engine was developed
 * inside its first host application. Accepted on read so existing snapshots,
 * operation logs and `.xwbk` packages keep opening; never written.
 */
export const LEGACY_WORKBOOK_SNAPSHOT_SCHEMA = 'taskrox.spreadsheet.workbook' as const
export const LEGACY_WORKBOOK_SNAPSHOT_SCHEMA_VERSION = 1 as const

export type WorkbookSnapshot = {
  schema: typeof WORKBOOK_SNAPSHOT_SCHEMA
  schemaVersion: typeof WORKBOOK_SNAPSHOT_SCHEMA_VERSION
  id: string
  name: string
  formatVersion: string
  currentSequence: number
  createdAt: string
  updatedAt: string
  /**
   * Named ranges, workbook-scoped. Optional and omitted when empty, so a
   * workbook without names serialises byte-identically to one written before
   * names existed.
   */
  namedRanges?: NamedRange[]
  sheets: SheetSnapshot[]
}

export type SheetSnapshot = {
  id: string
  name: string
  index: number
  rowCount: number
  columnCount: number
  /**
   * Sizing/visibility state. All optional; absent = defaults (no custom
   * sizes, nothing hidden, nothing frozen). Arrays are emitted sorted by
   * index and omitted when empty, so default state adds no bytes.
   */
  columnWidths?: Array<{ index: number; width: number }>
  rowHeights?: Array<{ index: number; height: number }>
  hiddenRows?: number[]
  hiddenColumns?: number[]
  frozenRows?: number
  frozenColumns?: number
  /** Protection state. Optional and omitted when empty (same rule). */
  protectedRanges?: ProtectedRange[]
  cells: CellSnapshot[]
}

export type CellSnapshot = {
  row: number
  column: number
  rawValue: string | null
  formula: string | null
  computedValue: CellValue
  displayValue: string | null
  valueType: Cell['valueType']
  styleId: string | null
  /**
   * Optional in the snapshot; older payloads omit it. Internally always
   * normalized to a non-undefined
   * value on `Cell` after deserialisation.
   */
  numberFormat?: string | null
  /** Rich style payload. Optional; omitted when null. */
  style?: CellStyle | null
  error: Cell['error']
  updatedAt: string
}

/** A version 1 snapshot: same body, previous kind string and version. */
export type LegacyWorkbookSnapshot = Omit<WorkbookSnapshot, 'schema' | 'schemaVersion'> & {
  schema: typeof LEGACY_WORKBOOK_SNAPSHOT_SCHEMA
  schemaVersion: typeof LEGACY_WORKBOOK_SNAPSHOT_SCHEMA_VERSION
}

/** Any snapshot the reader accepts. */
export type ReadableWorkbookSnapshot = WorkbookSnapshot | LegacyWorkbookSnapshot

export class SerializeError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'SerializeError'
  }
}

export function serializeWorkbook(workbook: Workbook): WorkbookSnapshot {
  const snapshot: WorkbookSnapshot = {
    schema: WORKBOOK_SNAPSHOT_SCHEMA,
    schemaVersion: WORKBOOK_SNAPSHOT_SCHEMA_VERSION,
    id: workbook.id,
    name: workbook.name,
    formatVersion: workbook.formatVersion,
    currentSequence: workbook.currentSequence,
    createdAt: workbook.createdAt,
    updatedAt: workbook.updatedAt,
    sheets: workbook.sheets
      .slice()
      .sort((a, b) => a.index - b.index)
      .map(serializeSheet),
  }
  if (workbook.namedRanges.length > 0) {
    // Code-point order, not localeCompare: the snapshot bytes (and so the
    // .xwbk checksum) must not depend on the host's locale.
    snapshot.namedRanges = workbook.namedRanges
      .slice()
      .sort((a, b) => {
        const x = a.name.toUpperCase()
        const y = b.name.toUpperCase()
        return x < y ? -1 : x > y ? 1 : 0
      })
      .map((n) => ({ name: n.name, sheetId: n.sheetId, range: n.range === null ? null : { ...n.range } }))
  }
  return snapshot
}

function serializeSheet(sheet: Sheet): SheetSnapshot {
  const cells: CellSnapshot[] = []
  const keys = Array.from(sheet.cells.keys()).sort(compareCellKeys)
  for (const key of keys) {
    const cell = sheet.cells.get(key)!
    const addr = cellAddressFromKey(key)
    cells.push({
      row: addr.row,
      column: addr.column,
      rawValue: cell.rawValue,
      formula: cell.formula,
      computedValue: cell.computedValue,
      displayValue: cell.displayValue,
      valueType: cell.valueType,
      styleId: cell.styleId,
      numberFormat: cell.numberFormat,
      ...(cell.style != null ? { style: cell.style } : {}),
      error: cell.error,
      updatedAt: cell.updatedAt,
    })
  }
  const snapshot: SheetSnapshot = {
    id: sheet.id,
    name: sheet.name,
    index: sheet.index,
    rowCount: sheet.rowCount,
    columnCount: sheet.columnCount,
    cells,
  }
  if (sheet.columnWidths.size > 0) {
    snapshot.columnWidths = Array.from(sheet.columnWidths.entries())
      .sort((a, b) => a[0] - b[0])
      .map(([index, width]) => ({ index, width }))
  }
  if (sheet.rowHeights.size > 0) {
    snapshot.rowHeights = Array.from(sheet.rowHeights.entries())
      .sort((a, b) => a[0] - b[0])
      .map(([index, height]) => ({ index, height }))
  }
  if (sheet.hiddenRows.size > 0) {
    snapshot.hiddenRows = Array.from(sheet.hiddenRows.values()).sort((a, b) => a - b)
  }
  if (sheet.hiddenColumns.size > 0) {
    snapshot.hiddenColumns = Array.from(sheet.hiddenColumns.values()).sort((a, b) => a - b)
  }
  if (sheet.frozenRows > 0) snapshot.frozenRows = sheet.frozenRows
  if (sheet.frozenColumns > 0) snapshot.frozenColumns = sheet.frozenColumns
  if (sheet.protectedRanges.length > 0) {
    snapshot.protectedRanges = sheet.protectedRanges.map((r) => ({ ...r }))
  }
  return snapshot
}

function compareCellKeys(a: string, b: string): number {
  const [ar, ac] = a.split(':').map(Number)
  const [br, bc] = b.split(':').map(Number)
  if (ar !== br) return ar - br
  return ac - bc
}

/**
 * Validate a snapshot of either supported version. Throws `SerializeError`
 * naming the first violation.
 */
export function validateSnapshot(snapshot: ReadableWorkbookSnapshot): void {
  if (typeof snapshot !== 'object' || snapshot === null) {
    throw new SerializeError('Snapshot must be an object')
  }
  const { schema, schemaVersion } = snapshot as { schema: unknown; schemaVersion: unknown }
  if (schema === WORKBOOK_SNAPSHOT_SCHEMA) {
    if (schemaVersion !== WORKBOOK_SNAPSHOT_SCHEMA_VERSION) {
      throw new SerializeError(`Unsupported workbook schema version: ${String(schemaVersion)}`)
    }
  } else if (schema === LEGACY_WORKBOOK_SNAPSHOT_SCHEMA) {
    if (schemaVersion !== LEGACY_WORKBOOK_SNAPSHOT_SCHEMA_VERSION) {
      throw new SerializeError(`Unsupported workbook schema version: ${String(schemaVersion)}`)
    }
  } else {
    throw new SerializeError(`Unknown workbook schema: ${String(schema)}`)
  }
  if (typeof snapshot.id !== 'string' || snapshot.id.length === 0) {
    throw new SerializeError('Snapshot id must be a non-empty string')
  }
  if (typeof snapshot.formatVersion !== 'string' || snapshot.formatVersion.length === 0) {
    throw new SerializeError('Snapshot formatVersion must be a non-empty string')
  }
  if (!Array.isArray(snapshot.sheets) || snapshot.sheets.length === 0) {
    throw new SerializeError('Snapshot must contain at least one sheet')
  }

  const seenIds = new Set<string>()
  const seenNames = new Set<string>()
  const seenIndices = new Set<number>()

  for (const sheet of snapshot.sheets) {
    if (typeof sheet.id !== 'string' || sheet.id.length === 0) {
      throw new SerializeError('Snapshot sheet id must be a non-empty string')
    }
    if (seenIds.has(sheet.id)) {
      throw new SerializeError(`Snapshot has duplicate sheet id: ${sheet.id}`)
    }
    seenIds.add(sheet.id)

    if (typeof sheet.name !== 'string' || sheet.name.length === 0) {
      throw new SerializeError(`Snapshot sheet ${sheet.id} has invalid name`)
    }
    if (seenNames.has(sheet.name)) {
      throw new SerializeError(`Snapshot has duplicate sheet name: ${sheet.name}`)
    }
    seenNames.add(sheet.name)

    if (!Number.isInteger(sheet.index) || sheet.index < 0) {
      throw new SerializeError(`Snapshot sheet ${sheet.id} has invalid index: ${sheet.index}`)
    }
    if (seenIndices.has(sheet.index)) {
      throw new SerializeError(`Snapshot has duplicate sheet index: ${sheet.index}`)
    }
    seenIndices.add(sheet.index)

    if (!Number.isInteger(sheet.rowCount) || sheet.rowCount < 1) {
      throw new SerializeError(`Snapshot sheet ${sheet.id} rowCount must be a positive integer, got ${sheet.rowCount}`)
    }
    if (!Number.isInteger(sheet.columnCount) || sheet.columnCount < 1) {
      throw new SerializeError(
        `Snapshot sheet ${sheet.id} columnCount must be a positive integer, got ${sheet.columnCount}`,
      )
    }

    validateSheetSizing(sheet)

    if (sheet.protectedRanges !== undefined) {
      try {
        assertProtectedRanges(`Snapshot sheet ${sheet.id} protectedRanges`, sheet.protectedRanges)
      } catch (err) {
        throw new SerializeError(err instanceof Error ? err.message : String(err))
      }
      for (const range of sheet.protectedRanges) {
        if (range.endRow >= sheet.rowCount || range.endColumn >= sheet.columnCount) {
          throw new SerializeError(`Snapshot sheet ${sheet.id} protectedRanges entry ${range.id} exceeds sheet bounds`)
        }
      }
    }

    if (!Array.isArray(sheet.cells)) {
      throw new SerializeError(`Snapshot sheet ${sheet.id} cells must be an array`)
    }
    const seenCellKeys = new Set<string>()
    for (const cell of sheet.cells) {
      if (!Number.isInteger(cell.row) || cell.row < 0) {
        throw new SerializeError(`Snapshot sheet ${sheet.id} cell row must be a non-negative integer, got ${cell.row}`)
      }
      if (!Number.isInteger(cell.column) || cell.column < 0) {
        throw new SerializeError(
          `Snapshot sheet ${sheet.id} cell column must be a non-negative integer, got ${cell.column}`,
        )
      }
      if (cell.row >= sheet.rowCount) {
        throw new SerializeError(
          `Snapshot sheet ${sheet.id} cell row ${cell.row} is outside declared rowCount ${sheet.rowCount}`,
        )
      }
      if (cell.column >= sheet.columnCount) {
        throw new SerializeError(
          `Snapshot sheet ${sheet.id} cell column ${cell.column} is outside declared columnCount ${sheet.columnCount}`,
        )
      }
      const key = `${cell.row}:${cell.column}`
      if (seenCellKeys.has(key)) {
        throw new SerializeError(`Snapshot sheet ${sheet.id} has duplicate cell at ${key}`)
      }
      seenCellKeys.add(key)
      try {
        assertCellValue(`Snapshot sheet ${sheet.id} cell ${key} computedValue`, cell.computedValue)
      } catch (err) {
        throw new SerializeError(err instanceof Error ? err.message : String(err))
      }
      if (cell.numberFormat != null && typeof cell.numberFormat !== 'string') {
        throw new SerializeError(
          `Snapshot sheet ${sheet.id} cell ${key} numberFormat must be a string or null, got ${typeof cell.numberFormat}`,
        )
      }
      if (cell.style != null) {
        try {
          assertCellStyle(`Snapshot sheet ${sheet.id} cell ${key} style`, cell.style)
        } catch (err) {
          throw new SerializeError(err instanceof Error ? err.message : String(err))
        }
      }
    }
  }

  if (snapshot.namedRanges !== undefined) {
    try {
      assertNamedRanges('Snapshot namedRanges', snapshot.namedRanges)
    } catch (err) {
      throw new SerializeError(err instanceof Error ? err.message : String(err))
    }
    for (const named of snapshot.namedRanges) {
      const sheet = snapshot.sheets.find((s) => s.id === named.sheetId)
      if (!sheet) {
        throw new SerializeError(`Snapshot namedRanges "${named.name}" references unknown sheet ${named.sheetId}`)
      }
      if (
        named.range !== null &&
        (named.range.endRow >= sheet.rowCount || named.range.endColumn >= sheet.columnCount)
      ) {
        throw new SerializeError(`Snapshot namedRanges "${named.name}" exceeds sheet bounds`)
      }
    }
  }
}

/**
 * Validate sizing/hidden/frozen metadata against sheet extents. Exported for
 * reuse by the CREATE_SHEET restore-payload validator —
 * restore payloads share the SheetSnapshot sizing shape.
 */
export function validateSheetSizing(
  sheet: Pick<
    SheetSnapshot,
    | 'id'
    | 'rowCount'
    | 'columnCount'
    | 'columnWidths'
    | 'rowHeights'
    | 'hiddenRows'
    | 'hiddenColumns'
    | 'frozenRows'
    | 'frozenColumns'
  >,
): void {
  const validateSizeArray = (
    label: string,
    arr: Array<{ index: number; width?: number; height?: number }> | undefined,
    extent: number,
    min: number,
    max: number,
    valueKey: 'width' | 'height',
  ): void => {
    if (arr === undefined) return
    if (!Array.isArray(arr)) {
      throw new SerializeError(`Snapshot sheet ${sheet.id} ${label} must be an array`)
    }
    const seen = new Set<number>()
    for (const entry of arr) {
      if (!Number.isInteger(entry.index) || entry.index < 0 || entry.index >= extent) {
        throw new SerializeError(
          `Snapshot sheet ${sheet.id} ${label} index must be an integer within 0..${extent - 1}, got ${String(entry.index)}`,
        )
      }
      if (seen.has(entry.index)) {
        throw new SerializeError(`Snapshot sheet ${sheet.id} ${label} has duplicate index ${entry.index}`)
      }
      seen.add(entry.index)
      const value = entry[valueKey]
      if (!Number.isInteger(value) || (value as number) < min || (value as number) > max) {
        throw new SerializeError(
          `Snapshot sheet ${sheet.id} ${label} ${valueKey} must be an integer within ${min}..${max}, got ${String(value)}`,
        )
      }
    }
  }
  validateSizeArray(
    'columnWidths',
    sheet.columnWidths,
    sheet.columnCount,
    MIN_COLUMN_WIDTH_PX,
    MAX_COLUMN_WIDTH_PX,
    'width',
  )
  validateSizeArray('rowHeights', sheet.rowHeights, sheet.rowCount, MIN_ROW_HEIGHT_PX, MAX_ROW_HEIGHT_PX, 'height')

  const validateHiddenArray = (label: string, arr: number[] | undefined, extent: number): void => {
    if (arr === undefined) return
    if (!Array.isArray(arr)) {
      throw new SerializeError(`Snapshot sheet ${sheet.id} ${label} must be an array`)
    }
    if (arr.length >= extent) {
      throw new SerializeError(
        `Snapshot sheet ${sheet.id} ${label} would hide every index; at least one must remain visible`,
      )
    }
    const seen = new Set<number>()
    for (const index of arr) {
      if (!Number.isInteger(index) || index < 0 || index >= extent) {
        throw new SerializeError(
          `Snapshot sheet ${sheet.id} ${label} index must be an integer within 0..${extent - 1}, got ${String(index)}`,
        )
      }
      if (seen.has(index)) {
        throw new SerializeError(`Snapshot sheet ${sheet.id} ${label} has duplicate index ${index}`)
      }
      seen.add(index)
    }
  }
  validateHiddenArray('hiddenRows', sheet.hiddenRows, sheet.rowCount)
  validateHiddenArray('hiddenColumns', sheet.hiddenColumns, sheet.columnCount)

  const validateFrozen = (label: string, value: number | undefined, extent: number): void => {
    if (value === undefined) return
    if (!Number.isInteger(value) || value < 0 || value >= extent) {
      throw new SerializeError(
        `Snapshot sheet ${sheet.id} ${label} must be an integer within 0..${extent - 1}, got ${String(value)}`,
      )
    }
  }
  validateFrozen('frozenRows', sheet.frozenRows, sheet.rowCount)
  validateFrozen('frozenColumns', sheet.frozenColumns, sheet.columnCount)
}

/**
 * Return `snapshot` in the current version. A version 1 snapshot gets the
 * current kind string and version; its body is copied unchanged. Validates
 * first, so the result is always a readable current snapshot.
 */
export function upgradeSnapshot(snapshot: ReadableWorkbookSnapshot): WorkbookSnapshot {
  validateSnapshot(snapshot)
  if (snapshot.schema === WORKBOOK_SNAPSHOT_SCHEMA) return snapshot
  return { ...snapshot, schema: WORKBOOK_SNAPSHOT_SCHEMA, schemaVersion: WORKBOOK_SNAPSHOT_SCHEMA_VERSION }
}

export function deserializeWorkbook(snapshot: ReadableWorkbookSnapshot): Workbook {
  validateSnapshot(snapshot)
  const sheets: Sheet[] = snapshot.sheets.map((s) => {
    const cells = new Map<string, Cell>()
    for (const c of s.cells) {
      cells.set(cellKey({ row: c.row, column: c.column }), {
        rawValue: c.rawValue,
        formula: c.formula,
        computedValue: c.computedValue,
        displayValue: c.displayValue,
        valueType: c.valueType,
        styleId: c.styleId,
        style: c.style ?? null,
        numberFormat: c.numberFormat ?? null,
        error: c.error,
        updatedAt: c.updatedAt,
      })
    }
    return {
      id: s.id,
      name: s.name,
      index: s.index,
      rowCount: s.rowCount,
      columnCount: s.columnCount,
      columnWidths: new Map((s.columnWidths ?? []).map((e) => [e.index, e.width])),
      rowHeights: new Map((s.rowHeights ?? []).map((e) => [e.index, e.height])),
      hiddenRows: new Set(s.hiddenRows ?? []),
      hiddenColumns: new Set(s.hiddenColumns ?? []),
      frozenRows: s.frozenRows ?? 0,
      frozenColumns: s.frozenColumns ?? 0,
      protectedRanges: (s.protectedRanges ?? []).map((r) => ({ ...r })),
      cells,
    }
  })
  return {
    id: snapshot.id,
    name: snapshot.name,
    formatVersion: snapshot.formatVersion,
    currentSequence: snapshot.currentSequence,
    createdAt: snapshot.createdAt,
    updatedAt: snapshot.updatedAt,
    sheets,
    namedRanges: (snapshot.namedRanges ?? []).map((n) => ({
      name: n.name,
      sheetId: n.sheetId,
      range: n.range === null ? null : { ...n.range },
    })),
  }
}

export function workbookToJson(workbook: Workbook): string {
  return JSON.stringify(serializeWorkbook(workbook))
}

export function workbookFromJson(json: string): Workbook {
  let parsed: ReadableWorkbookSnapshot
  try {
    parsed = JSON.parse(json) as ReadableWorkbookSnapshot
  } catch (err) {
    throw new SerializeError(`Workbook JSON is not valid JSON: ${(err as Error).message}`)
  }
  return deserializeWorkbook(parsed)
}
