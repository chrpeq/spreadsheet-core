import type { Cell, ProtectedRange, Sheet, Workbook } from './workbook.js'
import { shiftReferencesInFormula, shiftSpan } from './formula/rewrite.js'

/**
 * Model changes shared by the structural operations: INSERT/DELETE of rows
 * or columns move cells, sizing, hidden flags, frozen panes, protected
 * ranges, named ranges and formula text; RESIZE clamps ranges into a
 * smaller sheet. Every helper takes the axis as a parameter, so rows and
 * columns share one implementation.
 */

export type Axis = 'row' | 'column'
export type ShiftKind = 'insert' | 'delete'

/** Index → new index after an insert/delete, or null when the index was deleted. */
function shiftIndex(i: number, kind: ShiftKind, index: number, count: number): number | null {
  if (i < index) return i
  if (kind === 'insert') return i + count
  if (i < index + count) return null
  return i - count
}

/** Move every cell of `sheet` for an insert/delete of `count` rows or columns at `index`. */
export function shiftCells(
  sheet: Pick<Sheet, 'cells'>,
  axis: Axis,
  kind: ShiftKind,
  index: number,
  count: number,
): void {
  const moved: Array<[string, Cell]> = []
  for (const [key, cell] of sheet.cells) {
    const [r, c] = key.split(':').map(Number)
    const coord = axis === 'row' ? r : c
    if (coord < index) continue
    sheet.cells.delete(key)
    const next = shiftIndex(coord, kind, index, count)
    if (next === null) continue
    moved.push([axis === 'row' ? `${next}:${c}` : `${r}:${next}`, cell])
  }
  for (const [key, cell] of moved) sheet.cells.set(key, cell)
}

/** Shift a sparse per-index map (widths, heights) or set (hidden flags) the same way. */
export function shiftIndexed(
  target: Map<number, number> | Set<number>,
  kind: ShiftKind,
  index: number,
  count: number,
): void {
  if (target instanceof Map) {
    const moved: Array<[number, number]> = []
    for (const [i, v] of target) {
      if (i < index) continue
      target.delete(i)
      const next = shiftIndex(i, kind, index, count)
      if (next !== null) moved.push([next, v])
    }
    for (const [i, v] of moved) target.set(i, v)
    return
  }
  const moved: number[] = []
  for (const i of target) {
    if (i < index) continue
    target.delete(i)
    const next = shiftIndex(i, kind, index, count)
    if (next !== null) moved.push(next)
  }
  for (const i of moved) target.add(i)
}

/** Frozen-count adjustment: inserts/deletes strictly inside the frozen region grow/shrink it. */
export function adjustFrozen(frozen: number, kind: ShiftKind, index: number, count: number): number {
  if (index >= frozen) return frozen
  return kind === 'insert' ? frozen + count : frozen - Math.min(frozen - index, count)
}

/**
 * Shift a sheet's protected ranges for a row/column insert/delete. Ranges
 * fully inside a deleted band are dropped.
 */
export function shiftProtectedRanges(sheet: Sheet, axis: Axis, kind: ShiftKind, index: number, count: number): void {
  const next: ProtectedRange[] = []
  for (const range of sheet.protectedRanges) {
    const [start, end] = axis === 'row' ? [range.startRow, range.endRow] : [range.startColumn, range.endColumn]
    const shift = shiftSpan(start, end, kind, index, count)
    if (shift.kind === 'deleted') continue
    if (shift.kind === 'unchanged') {
      next.push(range)
      continue
    }
    next.push(
      axis === 'row'
        ? { ...range, startRow: shift.start, endRow: shift.end }
        : { ...range, startColumn: shift.start, endColumn: shift.end },
    )
  }
  sheet.protectedRanges = next
}

/**
 * Shift workbook named ranges anchored on `sheetId` for a structural op.
 * A range fully inside a deleted band becomes `range: null` —
 * the name survives as #REF! (Excel parity) rather than vanishing.
 */
export function shiftNamedRanges(
  workbook: Workbook,
  sheetId: string,
  axis: Axis,
  kind: ShiftKind,
  index: number,
  count: number,
): void {
  for (const named of workbook.namedRanges) {
    if (named.sheetId !== sheetId || named.range === null) continue
    const [start, end] =
      axis === 'row' ? [named.range.startRow, named.range.endRow] : [named.range.startColumn, named.range.endColumn]
    const shift = shiftSpan(start, end, kind, index, count)
    if (shift.kind === 'unchanged') continue
    if (shift.kind === 'deleted') {
      named.range = null
      continue
    }
    named.range =
      axis === 'row'
        ? { ...named.range, startRow: shift.start, endRow: shift.end }
        : { ...named.range, startColumn: shift.start, endColumn: shift.end }
  }
}

/** Clamp protection + named ranges into shrunken sheet bounds (RESIZE ops). */
export function clampRangesForResize(workbook: Workbook, sheet: Sheet): void {
  const next: ProtectedRange[] = []
  for (const range of sheet.protectedRanges) {
    if (range.startRow >= sheet.rowCount || range.startColumn >= sheet.columnCount) continue
    next.push({
      ...range,
      endRow: Math.min(range.endRow, sheet.rowCount - 1),
      endColumn: Math.min(range.endColumn, sheet.columnCount - 1),
    })
  }
  sheet.protectedRanges = next
  for (const named of workbook.namedRanges) {
    if (named.sheetId !== sheet.id || named.range === null) continue
    if (named.range.startRow >= sheet.rowCount || named.range.startColumn >= sheet.columnCount) {
      named.range = null
      continue
    }
    named.range = {
      ...named.range,
      endRow: Math.min(named.range.endRow, sheet.rowCount - 1),
      endColumn: Math.min(named.range.endColumn, sheet.columnCount - 1),
    }
  }
}

/**
 * Run a formula-text rewriter over every formula cell in the workbook. The
 * rewriter returns null for unchanged formulas; changed cells get formula +
 * rawValue updated in place. Computed and display values are left to the
 * caller's recalculation.
 */
export function rewriteFormulasInWorkbook(
  workbook: Workbook,
  updatedAt: string,
  rewrite: (formula: string, hostSheetName: string) => string | null,
): void {
  for (const sheet of workbook.sheets) {
    for (const [key, cell] of sheet.cells.entries()) {
      if (!cell.formula) continue
      const next = rewrite(cell.formula, sheet.name)
      if (next === null) continue
      sheet.cells.set(key, {
        ...cell,
        formula: next,
        rawValue: cell.rawValue === cell.formula ? next : cell.rawValue,
        updatedAt,
      })
    }
  }
}

/**
 * Apply a row/column insert or delete to `sheet` and everything that points
 * into it: cells, sizing, hidden flags, frozen panes, protected ranges,
 * named ranges, the sheet extent and formula text workbook-wide. Formula
 * values are NOT recalculated here; the caller does that once.
 */
export function applyStructuralShift(
  workbook: Workbook,
  sheet: Sheet,
  axis: Axis,
  kind: ShiftKind,
  index: number,
  count: number,
  updatedAt: string,
): void {
  shiftCells(sheet, axis, kind, index, count)
  if (axis === 'row') {
    shiftIndexed(sheet.rowHeights, kind, index, count)
    shiftIndexed(sheet.hiddenRows, kind, index, count)
    sheet.frozenRows = adjustFrozen(sheet.frozenRows, kind, index, count)
    sheet.rowCount = kind === 'insert' ? sheet.rowCount + count : Math.max(1, sheet.rowCount - count)
  } else {
    shiftIndexed(sheet.columnWidths, kind, index, count)
    shiftIndexed(sheet.hiddenColumns, kind, index, count)
    sheet.frozenColumns = adjustFrozen(sheet.frozenColumns, kind, index, count)
    sheet.columnCount = kind === 'insert' ? sheet.columnCount + count : Math.max(1, sheet.columnCount - count)
  }
  shiftProtectedRanges(sheet, axis, kind, index, count)
  shiftNamedRanges(workbook, sheet.id, axis, kind, index, count)
  const targetSheetName = sheet.name
  rewriteFormulasInWorkbook(workbook, updatedAt, (formula, hostSheetName) =>
    shiftReferencesInFormula(formula, { targetSheetName, hostSheetName, axis, kind, index, count }),
  )
}
