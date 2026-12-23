import type { CellAddress } from './address.js'
import type { Sheet } from './workbook.js'
import {
  assertCellStyle,
  assertCellValue,
  assertNamedRange,
  assertNonEmptyString,
  assertNonNegativeInt,
  assertNumberFormat,
  assertPositiveInt,
  assertProtectedRanges,
  assertStringOrNull,
} from './workbook.js'
import { validateSheetSizing } from './serialize.js'
import {
  OperationError,
  type CellPayload,
  type SheetRestorePayload,
  type StructuralRestore,
} from './operation-types.js'

/**
 * Payload validators for `applyOperation`. Each runs before the op mutates
 * anything, so a rejected op leaves the workbook exactly as it was. Errors
 * thrown by the model validators (`WorkbookError`, `SerializeError`) are
 * wrapped into `OperationError` at the `applyOperation` boundary.
 */

export function assertCellInBounds(
  label: string,
  sheet: Pick<Sheet, 'id' | 'rowCount' | 'columnCount'>,
  address: CellAddress,
): void {
  if (address.row >= sheet.rowCount) {
    throw new OperationError(`${label}: row ${address.row} is outside sheet ${sheet.id} rowCount ${sheet.rowCount}`)
  }
  if (address.column >= sheet.columnCount) {
    throw new OperationError(
      `${label}: column ${address.column} is outside sheet ${sheet.id} columnCount ${sheet.columnCount}`,
    )
  }
}

/** A captured or pasted cell: value, style and format shapes plus string-or-null text fields. */
export function assertCellPayload(label: string, cell: unknown): asserts cell is CellPayload {
  if (typeof cell !== 'object' || cell === null) {
    throw new OperationError(`${label} must be an object`)
  }
  const c = cell as CellPayload
  assertCellValue(`${label}.computedValue`, c.computedValue)
  assertStringOrNull(`${label}.rawValue`, c.rawValue)
  assertStringOrNull(`${label}.formula`, c.formula)
  assertStringOrNull(`${label}.styleId`, c.styleId)
  if (c.style != null) assertCellStyle(`${label}.style`, c.style)
  assertNumberFormat(`${label}.numberFormat`, c.numberFormat)
}

/**
 * `{ row, column, cell }` entries: non-negative coordinates inside
 * `extent` (after any offset the caller adds), no duplicates, valid cells.
 */
export function assertCellEntries(
  label: string,
  entries: unknown,
  extent: { rowCount: number; columnCount: number; rowOffset?: number; columnOffset?: number },
): asserts entries is Array<{ row: number; column: number; cell: CellPayload }> {
  if (!Array.isArray(entries)) throw new OperationError(`${label} must be an array`)
  const rowOffset = extent.rowOffset ?? 0
  const columnOffset = extent.columnOffset ?? 0
  const seen = new Set<string>()
  for (const entry of entries) {
    if (typeof entry !== 'object' || entry === null) {
      throw new OperationError(`${label} entries must be objects`)
    }
    const e = entry as { row: unknown; column: unknown; cell: unknown }
    assertNonNegativeInt(`${label}.row`, e.row)
    assertNonNegativeInt(`${label}.column`, e.column)
    const row = (e.row as number) + rowOffset
    const column = (e.column as number) + columnOffset
    if (row >= extent.rowCount || column >= extent.columnCount) {
      throw new OperationError(
        `${label} entry ${row}:${column} is outside the ${extent.rowCount}x${extent.columnCount} sheet extent`,
      )
    }
    const key = `${row}:${column}`
    if (seen.has(key)) throw new OperationError(`${label} has a duplicate entry at ${key}`)
    seen.add(key)
    assertCellPayload(`${label}.cell`, e.cell)
  }
}

/**
 * Validate a builder-supplied SheetRestorePayload with the same invariants as
 * live writes: dimensions, index, sizing/hidden/frozen metadata, protection,
 * named ranges, per-cell addresses vs the restored extents, and per-cell
 * value/style/format shapes.
 */
export function assertSheetRestorePayload(label: string, restore: SheetRestorePayload, sheetId: string): void {
  if (typeof restore !== 'object' || restore === null) {
    throw new OperationError(`${label} must be an object`)
  }
  assertNonEmptyString(`${label}.name`, restore.name)
  assertNonNegativeInt(`${label}.index`, restore.index)
  assertPositiveInt(`${label}.rowCount`, restore.rowCount)
  assertPositiveInt(`${label}.columnCount`, restore.columnCount)
  validateSheetSizing({
    id: 'restore',
    rowCount: restore.rowCount,
    columnCount: restore.columnCount,
    columnWidths: restore.columnWidths,
    rowHeights: restore.rowHeights,
    hiddenRows: restore.hiddenRows,
    hiddenColumns: restore.hiddenColumns,
    frozenRows: restore.frozenRows,
    frozenColumns: restore.frozenColumns,
  })
  if (restore.protectedRanges !== undefined) {
    assertProtectedRanges(`${label}.protectedRanges`, restore.protectedRanges)
    for (const range of restore.protectedRanges) {
      if (range.endRow >= restore.rowCount || range.endColumn >= restore.columnCount) {
        throw new OperationError(`${label}.protectedRanges entry ${range.id} exceeds restored sheet bounds`)
      }
    }
  }
  if (restore.namedRanges !== undefined) {
    if (!Array.isArray(restore.namedRanges)) {
      throw new OperationError(`${label}.namedRanges must be an array`)
    }
    for (const entry of restore.namedRanges) {
      assertNamedRange(`${label}.namedRanges`, entry)
      // Captured names must anchor on the restored sheet and fit its bounds —
      // a foreign sheetId or oversized span would smuggle state past the
      // SET_NAMED_RANGE validators.
      if (entry.sheetId !== sheetId) {
        throw new OperationError(`${label}.namedRanges entry "${entry.name}" must reference the restored sheet`)
      }
      if (
        entry.range !== null &&
        (entry.range.endRow >= restore.rowCount || entry.range.endColumn >= restore.columnCount)
      ) {
        throw new OperationError(`${label}.namedRanges entry "${entry.name}" exceeds restored sheet bounds`)
      }
    }
  }
  assertCellEntries(`${label}.cells`, restore.cells, { rowCount: restore.rowCount, columnCount: restore.columnCount })
}

/**
 * Validate the restore carried by an undo-of-delete INSERT_ROW/INSERT_COLUMN
 * against the sheet extent the insert will produce, before the insert shifts
 * anything.
 */
export function assertStructuralRestore(
  label: string,
  restore: StructuralRestore,
  extentAfterInsert: { rowCount: number; columnCount: number },
): void {
  if (typeof restore !== 'object' || restore === null) {
    throw new OperationError(`${label} must be an object`)
  }
  assertCellEntries(`${label}.deletedCells`, restore.deletedCells, extentAfterInsert)
  if (restore.refLossFormulas === undefined) return
  if (!Array.isArray(restore.refLossFormulas)) {
    throw new OperationError(`${label}.refLossFormulas must be an array`)
  }
  for (const lost of restore.refLossFormulas) {
    if (typeof lost !== 'object' || lost === null) {
      throw new OperationError(`${label}.refLossFormulas entries must be objects`)
    }
    assertNonEmptyString(`${label}.refLossFormulas.sheetId`, lost.sheetId)
    assertNonNegativeInt(`${label}.refLossFormulas.row`, lost.row)
    assertNonNegativeInt(`${label}.refLossFormulas.column`, lost.column)
    assertNonEmptyString(`${label}.refLossFormulas.formula`, lost.formula)
    assertStringOrNull(`${label}.refLossFormulas.rawValue`, lost.rawValue)
  }
}

export function assertSizePx(label: string, value: unknown, min: number, max: number): asserts value is number | null {
  if (value === null) return
  if (typeof value !== 'number' || !Number.isInteger(value)) {
    throw new OperationError(`${label} must be an integer px value or null, got ${String(value)}`)
  }
  if (value < min || value > max) {
    throw new OperationError(`${label} must be within ${min}..${max}px, got ${value}`)
  }
}

export function assertHiddenEntries(
  label: string,
  entries: unknown,
  extent: number,
): asserts entries is Array<{ index: number; hidden: boolean }> {
  if (!Array.isArray(entries) || entries.length === 0) {
    throw new OperationError(`${label} must be a non-empty array`)
  }
  const seen = new Set<number>()
  for (const entry of entries) {
    if (typeof entry !== 'object' || entry === null) {
      throw new OperationError(`${label} entries must be objects`)
    }
    const e = entry as { index?: unknown; hidden?: unknown }
    if (typeof e.index !== 'number' || !Number.isInteger(e.index) || e.index < 0 || e.index >= extent) {
      throw new OperationError(
        `${label} entry index must be an integer within 0..${extent - 1}, got ${String(e.index)}`,
      )
    }
    if (typeof e.hidden !== 'boolean') {
      throw new OperationError(`${label} entry hidden must be a boolean, got ${String(e.hidden)}`)
    }
    if (seen.has(e.index)) {
      throw new OperationError(`${label} has duplicate entry for index ${e.index}`)
    }
    seen.add(e.index)
  }
}
