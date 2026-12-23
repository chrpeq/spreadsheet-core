import type { Cell, NamedRange, Sheet, Workbook } from './workbook.js'
import {
  assertCellAddress,
  assertCellStyle,
  assertCellValue,
  assertNamedRange,
  assertNonEmptyString,
  assertNonNegativeInt,
  assertNumberFormat,
  assertPositiveInt,
  assertProtectedRanges,
  assertStringOrNull,
  clearCell,
  createBlankCell,
  createEmptySheetSizing,
  DEFAULT_COLUMN_COUNT,
  DEFAULT_ROW_COUNT,
  deriveDisplayValue,
  findSheetByName,
  getCell,
  getSheet,
  MAX_COLUMN_WIDTH_PX,
  MAX_ROW_HEIGHT_PX,
  MIN_COLUMN_WIDTH_PX,
  MIN_ROW_HEIGHT_PX,
  nextSheetIndex,
  reindexSheets,
  setCell,
} from './workbook.js'
import { deserializeWorkbook, validateSnapshot } from './serialize.js'
import { rewriteSheetNameInFormula } from './formula/rewrite.js'
import { recalculateAllFormulas } from './full-recalc.js'
import type { CellRef } from './formula/dependency.js'
import {
  applyStructuralShift,
  clampRangesForResize,
  rewriteFormulasInWorkbook,
  type Axis,
  type ShiftKind,
} from './structural.js'
import {
  assertCellEntries,
  assertCellInBounds,
  assertHiddenEntries,
  assertSheetRestorePayload,
  assertSizePx,
  assertStructuralRestore,
} from './operation-validate.js'
import {
  OperationError,
  type AppendResult,
  type CellPayload,
  type Operation,
  type OperationOf,
  type OperationType,
  type StructuralRestore,
} from './operation-types.js'

/**
 * Apply one operation to the workbook in place.
 *
 * Every handler validates its whole payload before it mutates anything, so
 * a rejected op leaves the workbook untouched. Any error a handler raises
 * reaches the caller as an `OperationError` (model validators' own errors
 * are kept as `cause`). Handlers return the refs whose computed value
 * changed through recalculation.
 */
type ApplyHandler<T extends OperationType> = (workbook: Workbook, op: OperationOf<T>) => CellRef[]

const NO_REFS: CellRef[] = []

export function applyOperation(workbook: Workbook, op: Operation): AppendResult {
  if (op.workbookId !== workbook.id) {
    throw new OperationError(`Operation workbook mismatch: expected ${workbook.id}, got ${op.workbookId}`, {
      code: 'WORKBOOK_MISMATCH',
    })
  }
  if (op.sequence !== workbook.currentSequence + 1) {
    throw new OperationError(
      `Out-of-order operation: expected sequence ${workbook.currentSequence + 1}, got ${op.sequence}`,
      {
        code: 'OUT_OF_ORDER',
      },
    )
  }
  if (op.baseSequence !== null && op.baseSequence !== workbook.currentSequence) {
    throw new OperationError(`Stale baseSequence: expected ${workbook.currentSequence}, got ${op.baseSequence}`, {
      code: 'STALE_BASE_SEQUENCE',
    })
  }
  if (!Object.hasOwn(APPLY_HANDLERS, op.operationType)) {
    throw new OperationError(`Unhandled operation type: ${String(op.operationType)}`)
  }
  const handler = APPLY_HANDLERS[op.operationType] as ApplyHandler<OperationType>
  let recalculatedRefs: CellRef[]
  try {
    recalculatedRefs = handler(workbook, op as OperationOf<OperationType>)
  } catch (err) {
    if (err instanceof OperationError) throw err
    throw new OperationError(err instanceof Error ? err.message : String(err), { cause: err })
  }
  workbook.currentSequence = op.sequence
  workbook.updatedAt = op.createdAt
  return { workbook, appliedSequence: op.sequence, recalculatedRefs }
}

export function replayOperations(workbook: Workbook, operations: Operation[]): Workbook {
  if (operations.length === 0) return workbook
  const sorted = [...operations].sort((a, b) => a.sequence - b.sequence)
  for (const op of sorted) {
    if (op.sequence <= workbook.currentSequence) continue
    applyOperation(workbook, op)
  }
  return workbook
}

export function deduplicateByClientOperationId(operations: Operation[]): Operation[] {
  const seen = new Set<string>()
  const out: Operation[] = []
  for (const op of operations) {
    const key = `${op.workbookId}|${op.actorId}|${op.clientOperationId}`
    if (seen.has(key)) continue
    seen.add(key)
    out.push(op)
  }
  return out
}

// ── Shared cell writes ─────────────────────────────────────────────────

function cellFromPayload(payload: CellPayload, numberFormat: string | null, updatedAt: string): Cell {
  return {
    rawValue: payload.rawValue,
    formula: payload.formula,
    computedValue: payload.computedValue,
    displayValue: deriveDisplayValue(payload.computedValue),
    valueType: payload.computedValue.kind,
    styleId: payload.styleId,
    style: payload.style ?? null,
    numberFormat,
    error: payload.computedValue.kind === 'error' ? payload.computedValue.code : null,
    updatedAt,
  }
}

/** A fully blank payload: pasting it clears the target, which keeps PASTE_RANGE exactly invertible. */
function isBlankPayload(cell: CellPayload): boolean {
  return (
    cell.rawValue === null &&
    cell.formula === null &&
    cell.computedValue.kind === 'blank' &&
    cell.styleId === null &&
    (cell.style ?? null) === null &&
    (cell.numberFormat ?? null) === null
  )
}

function sameName(a: string, b: string): boolean {
  return a.toUpperCase() === b.toUpperCase()
}

// ── Workbook and sheet handlers ────────────────────────────────────────

const applyRenameWorkbook: ApplyHandler<'RENAME_WORKBOOK'> = (workbook, op) => {
  assertNonEmptyString('RENAME_WORKBOOK.newName', op.payload.newName)
  if (typeof op.payload.oldName !== 'string') throw new OperationError('RENAME_WORKBOOK.oldName must be a string')
  workbook.name = op.payload.newName
  return NO_REFS
}

function assertSheetIdentity(label: string, sheetId: unknown, name: unknown): void {
  assertNonEmptyString(`${label}.sheetId`, sheetId)
  assertNonEmptyString(`${label}.name`, name)
}

const applyCreateSheet: ApplyHandler<'CREATE_SHEET'> = (workbook, op) => {
  const { sheetId, name, restore } = op.payload
  assertSheetIdentity('CREATE_SHEET', sheetId, name)
  if (workbook.sheets.some((s) => s.id === sheetId)) {
    throw new OperationError(`Sheet id already exists: ${sheetId}`)
  }
  if (findSheetByName(workbook, name)) {
    throw new OperationError(`Sheet name already exists: ${name}`)
  }
  if (!restore) {
    workbook.sheets.push({
      id: sheetId,
      name,
      index: nextSheetIndex(workbook),
      rowCount: DEFAULT_ROW_COUNT,
      columnCount: DEFAULT_COLUMN_COUNT,
      ...createEmptySheetSizing(),
      cells: new Map(),
      protectedRanges: [],
    })
    return NO_REFS
  }
  // Undo of DELETE_SHEET: recreate with captured content/sizing at the
  // original index.
  assertSheetRestorePayload('CREATE_SHEET.restore', restore, sheetId)
  const sheet: Sheet = {
    id: sheetId,
    name,
    index: restore.index,
    rowCount: restore.rowCount,
    columnCount: restore.columnCount,
    columnWidths: new Map((restore.columnWidths ?? []).map((e) => [e.index, e.width])),
    rowHeights: new Map((restore.rowHeights ?? []).map((e) => [e.index, e.height])),
    hiddenRows: new Set(restore.hiddenRows ?? []),
    hiddenColumns: new Set(restore.hiddenColumns ?? []),
    frozenRows: restore.frozenRows ?? 0,
    frozenColumns: restore.frozenColumns ?? 0,
    protectedRanges: (restore.protectedRanges ?? []).map((r) => ({ ...r })),
    cells: new Map(),
  }
  for (const entry of restore.cells) {
    setCell(sheet, entry, cellFromPayload(entry.cell, entry.cell.numberFormat ?? null, op.createdAt))
  }
  // Shift existing sheets at/after the original index right.
  for (const s of workbook.sheets) {
    if (s.index >= restore.index) s.index += 1
  }
  workbook.sheets.push(sheet)
  reindexSheets(workbook)
  // Re-establish captured named ranges unless the name was redefined
  // (non-null range) in the interim — see SheetRestorePayload doc.
  for (const captured of restore.namedRanges ?? []) {
    const existing = workbook.namedRanges.find((n) => sameName(n.name, captured.name))
    const range = captured.range === null ? null : { ...captured.range }
    if (existing === undefined) {
      workbook.namedRanges.push({ name: captured.name, sheetId: captured.sheetId, range })
    } else if (existing.range === null && existing.sheetId === captured.sheetId) {
      existing.range = range
    }
  }
  return recalculateAllFormulas(workbook, op.createdAt)
}

const applyRenameSheet: ApplyHandler<'RENAME_SHEET'> = (workbook, op) => {
  const { newName } = op.payload
  assertNonEmptyString('RENAME_SHEET.newName', newName)
  const sheet = getSheet(workbook, op.payload.sheetId)
  if (newName !== sheet.name && findSheetByName(workbook, newName)) {
    throw new OperationError(`Sheet name already exists: ${newName}`)
  }
  const oldName = sheet.name
  if (oldName === newName) return NO_REFS
  sheet.name = newName
  // Cross-sheet formulas like ='Old name'!A1 follow the rename.
  rewriteFormulasInWorkbook(workbook, op.createdAt, (formula) => rewriteSheetNameInFormula(formula, oldName, newName))
  // A formula that already named the new sheet (and was #REF! until now)
  // resolves only after a recalculation.
  return recalculateAllFormulas(workbook, op.createdAt)
}

const applyDeleteSheet: ApplyHandler<'DELETE_SHEET'> = (workbook, op) => {
  const idx = workbook.sheets.findIndex((s) => s.id === op.payload.sheetId)
  if (idx === -1) throw new OperationError(`Sheet not found: ${op.payload.sheetId}`)
  if (workbook.sheets.length === 1) throw new OperationError('Cannot delete the last sheet')
  workbook.sheets.splice(idx, 1)
  reindexSheets(workbook)
  // Names anchored on the deleted sheet survive as #REF! (range: null),
  // Excel parity — redefining or deleting the name is a separate user act.
  // The deleting actor's undo restores them via the CREATE_SHEET restore.
  for (const named of workbook.namedRanges) {
    if (named.sheetId === op.payload.sheetId) named.range = null
  }
  // Formulas on remaining sheets that referenced the deleted sheet
  // re-evaluate to #REF! here.
  return recalculateAllFormulas(workbook, op.createdAt)
}

const applyMoveSheet: ApplyHandler<'MOVE_SHEET'> = (workbook, op) => {
  const ordered = workbook.sheets.slice().sort((a, b) => a.index - b.index)
  const currentIndex = ordered.findIndex((s) => s.id === op.payload.sheetId)
  if (currentIndex === -1) throw new OperationError(`Sheet not found: ${op.payload.sheetId}`)
  if (currentIndex !== op.payload.oldIndex) {
    throw new OperationError(`MOVE_SHEET oldIndex mismatch: expected ${op.payload.oldIndex}, got ${currentIndex}`)
  }
  if (!Number.isInteger(op.payload.newIndex) || op.payload.newIndex < 0 || op.payload.newIndex >= ordered.length) {
    throw new OperationError(`MOVE_SHEET newIndex out of bounds: ${op.payload.newIndex} (length ${ordered.length})`)
  }
  const [moved] = ordered.splice(currentIndex, 1)
  ordered.splice(op.payload.newIndex, 0, moved)
  ordered.forEach((s, i) => {
    s.index = i
  })
  workbook.sheets = ordered
  return NO_REFS
}

// ── Cell handlers ──────────────────────────────────────────────────────

const applySetCellValue: ApplyHandler<'SET_CELL_VALUE'> = (workbook, op) => {
  const p = op.payload
  assertCellAddress(p.address)
  assertCellValue('SET_CELL_VALUE.computedValue', p.computedValue)
  assertStringOrNull('SET_CELL_VALUE.rawValue', p.rawValue)
  assertStringOrNull('SET_CELL_VALUE.formula', p.formula)
  // The old* fields are inverse metadata replayed verbatim on undo —
  // validate at append so a poisoned capture cannot enter the log.
  assertStringOrNull('SET_CELL_VALUE.oldRawValue', p.oldRawValue)
  assertStringOrNull('SET_CELL_VALUE.oldFormula', p.oldFormula)
  assertCellValue('SET_CELL_VALUE.oldComputedValue', p.oldComputedValue)
  const sheet = getSheet(workbook, p.sheetId)
  assertCellInBounds('SET_CELL_VALUE', sheet, p.address)
  const existing = getCell(sheet, p.address)
  setCell(
    sheet,
    p.address,
    cellFromPayload(
      {
        rawValue: p.rawValue,
        formula: p.formula,
        computedValue: p.computedValue,
        styleId: existing?.styleId ?? null,
        style: existing?.style ?? null,
      },
      existing?.numberFormat ?? null,
      op.createdAt,
    ),
  )
  // Apply and replay never trust the op's computed value for formula
  // cells: they re-evaluate with the op's deterministic clock, and
  // dependents update in the same apply.
  return recalculateAllFormulas(workbook, op.createdAt)
}

const applyClearCell: ApplyHandler<'CLEAR_CELL'> = (workbook, op) => {
  const p = op.payload
  assertCellAddress(p.address)
  const sheet = getSheet(workbook, p.sheetId)
  assertCellInBounds('CLEAR_CELL', sheet, p.address)
  // Capture fields are inverse metadata replayed verbatim on undo.
  assertStringOrNull('CLEAR_CELL.oldRawValue', p.oldRawValue)
  assertStringOrNull('CLEAR_CELL.oldFormula', p.oldFormula)
  assertCellValue('CLEAR_CELL.oldComputedValue', p.oldComputedValue)
  if (p.oldStyleId !== undefined) assertStringOrNull('CLEAR_CELL.oldStyleId', p.oldStyleId)
  if (p.oldStyle != null) assertCellStyle('CLEAR_CELL.oldStyle', p.oldStyle)
  assertNumberFormat('CLEAR_CELL.oldNumberFormat', p.oldNumberFormat)
  clearCell(sheet, p.address)
  return recalculateAllFormulas(workbook, op.createdAt)
}

const applySetCellStyle: ApplyHandler<'SET_CELL_STYLE'> = (workbook, op) => {
  const p = op.payload
  assertCellAddress(p.address)
  const sheet = getSheet(workbook, p.sheetId)
  assertCellInBounds('SET_CELL_STYLE', sheet, p.address)
  assertStringOrNull('SET_CELL_STYLE.newStyleId', p.newStyleId)
  assertStringOrNull('SET_CELL_STYLE.oldStyleId', p.oldStyleId)
  if (p.newStyle != null) assertCellStyle('SET_CELL_STYLE.newStyle', p.newStyle)
  if (p.oldStyle != null) assertCellStyle('SET_CELL_STYLE.oldStyle', p.oldStyle)
  const existing = getCell(sheet, p.address) ?? createBlankCell(op.createdAt)
  setCell(sheet, p.address, {
    ...existing,
    styleId: p.newStyleId,
    // undefined = op without a rich style, leave it untouched; null = clear.
    style: p.newStyle === undefined ? existing.style : p.newStyle,
    updatedAt: op.createdAt,
  })
  return NO_REFS
}

const applySetCellFormat: ApplyHandler<'SET_CELL_FORMAT'> = (workbook, op) => {
  const p = op.payload
  assertCellAddress(p.address)
  const sheet = getSheet(workbook, p.sheetId)
  assertCellInBounds('SET_CELL_FORMAT', sheet, p.address)
  assertNumberFormat('SET_CELL_FORMAT.newFormat', p.newFormat)
  // oldFormat is replayed as the inverse's newFormat — validate at append.
  assertNumberFormat('SET_CELL_FORMAT.oldFormat', p.oldFormat)
  const existing = getCell(sheet, p.address) ?? createBlankCell(op.createdAt)
  setCell(sheet, p.address, { ...existing, numberFormat: p.newFormat ?? null, updatedAt: op.createdAt })
  return NO_REFS
}

const applyPasteRange: ApplyHandler<'PASTE_RANGE'> = (workbook, op) => {
  const p = op.payload
  assertNonNegativeInt('PASTE_RANGE.targetRow', p.targetRow)
  assertNonNegativeInt('PASTE_RANGE.targetColumn', p.targetColumn)
  const sheet = getSheet(workbook, p.sheetId)
  // Validate every entry before the first write: a bad entry anywhere in
  // the payload rejects the whole paste with the sheet untouched.
  assertCellEntries('PASTE_RANGE.cells', p.cells, {
    rowCount: sheet.rowCount,
    columnCount: sheet.columnCount,
    rowOffset: p.targetRow,
    columnOffset: p.targetColumn,
  })
  for (const entry of p.cells) {
    const target = { row: p.targetRow + entry.row, column: p.targetColumn + entry.column }
    if (isBlankPayload(entry.cell)) {
      // Undoing a paste over empty cells removes them again instead of
      // leaving blank records.
      clearCell(sheet, target)
      continue
    }
    // A payload carrying numberFormat (undo restores) wins; one without it
    // keeps the paste target's format.
    const numberFormat =
      entry.cell.numberFormat !== undefined ? entry.cell.numberFormat : (getCell(sheet, target)?.numberFormat ?? null)
    setCell(sheet, target, cellFromPayload(entry.cell, numberFormat, op.createdAt))
  }
  return recalculateAllFormulas(workbook, op.createdAt)
}

const applyClearRange: ApplyHandler<'CLEAR_RANGE'> = (workbook, op) => {
  const { startRow, endRow, startColumn, endColumn } = op.payload
  assertNonNegativeInt('CLEAR_RANGE.startRow', startRow)
  assertNonNegativeInt('CLEAR_RANGE.startColumn', startColumn)
  assertNonNegativeInt('CLEAR_RANGE.endRow', endRow)
  assertNonNegativeInt('CLEAR_RANGE.endColumn', endColumn)
  if (endRow < startRow || endColumn < startColumn) {
    throw new OperationError(
      `CLEAR_RANGE end must be >= start (rows ${startRow}..${endRow}, cols ${startColumn}..${endColumn})`,
    )
  }
  const sheet = getSheet(workbook, op.payload.sheetId)
  if (endRow >= sheet.rowCount) {
    throw new OperationError(`CLEAR_RANGE.endRow (${endRow}) is outside sheet ${sheet.id} rowCount ${sheet.rowCount}`)
  }
  if (endColumn >= sheet.columnCount) {
    throw new OperationError(
      `CLEAR_RANGE.endColumn (${endColumn}) is outside sheet ${sheet.id} columnCount ${sheet.columnCount}`,
    )
  }
  for (let r = startRow; r <= endRow; r++) {
    for (let c = startColumn; c <= endColumn; c++) {
      clearCell(sheet, { row: r, column: c })
    }
  }
  return recalculateAllFormulas(workbook, op.createdAt)
}

// ── Structural handlers ────────────────────────────────────────────────

type StructuralArgs = {
  label: string
  sheetId: string
  axis: Axis
  kind: ShiftKind
  index: number
  count: number
  restore?: StructuralRestore
}

/**
 * INSERT/DELETE of rows or columns: validate, shift, write any
 * undo-of-delete restore, then recalculate once so `recalculatedRefs`
 * reports every cell whose value changed.
 */
function applyStructural(workbook: Workbook, createdAt: string, args: StructuralArgs): CellRef[] {
  const { label, axis, kind, index, count, restore } = args
  const indexField = axis === 'row' ? 'rowIndex' : 'columnIndex'
  const countField = axis === 'row' ? 'rowCount' : 'columnCount'
  assertNonNegativeInt(`${label}.${indexField}`, index)
  assertPositiveInt(`${label}.${countField}`, count)
  const sheet = getSheet(workbook, args.sheetId)
  const extent = axis === 'row' ? sheet.rowCount : sheet.columnCount
  if (kind === 'insert' && index > extent) {
    throw new OperationError(`${label}.${indexField} (${index}) exceeds current sheet ${countField} ${extent}`)
  }
  if (kind === 'delete' && index + count > extent) {
    throw new OperationError(`${label} range (${index}..${index + count - 1}) exceeds sheet ${countField} ${extent}`)
  }
  if (restore) {
    assertStructuralRestore(`${label}.restore`, restore, {
      rowCount: axis === 'row' ? sheet.rowCount + count : sheet.rowCount,
      columnCount: axis === 'column' ? sheet.columnCount + count : sheet.columnCount,
    })
  }
  applyStructuralShift(workbook, sheet, axis, kind, index, count, createdAt)
  if (restore) writeStructuralRestore(workbook, sheet, restore, createdAt)
  return recalculateAllFormulas(workbook, createdAt)
}

/** Restore band content + #REF!-lost formulas after an undo-of-delete shift. */
function writeStructuralRestore(workbook: Workbook, sheet: Sheet, restore: StructuralRestore, createdAt: string): void {
  for (const entry of restore.deletedCells) {
    setCell(sheet, entry, cellFromPayload(entry.cell, entry.cell.numberFormat ?? null, createdAt))
  }
  for (const lost of restore.refLossFormulas ?? []) {
    const target = workbook.sheets.find((s) => s.id === lost.sheetId)
    if (!target) continue
    const address = { row: lost.row, column: lost.column }
    const existing = getCell(target, address) ?? createBlankCell(createdAt)
    setCell(target, address, {
      ...existing,
      formula: lost.formula,
      rawValue: lost.rawValue ?? lost.formula,
      updatedAt: createdAt,
    })
  }
}

const applyInsertRow: ApplyHandler<'INSERT_ROW'> = (workbook, op) =>
  applyStructural(workbook, op.createdAt, {
    label: 'INSERT_ROW',
    sheetId: op.payload.sheetId,
    axis: 'row',
    kind: 'insert',
    index: op.payload.rowIndex,
    count: op.payload.rowCount,
    restore: op.payload.restore,
  })

const applyDeleteRow: ApplyHandler<'DELETE_ROW'> = (workbook, op) =>
  applyStructural(workbook, op.createdAt, {
    label: 'DELETE_ROW',
    sheetId: op.payload.sheetId,
    axis: 'row',
    kind: 'delete',
    index: op.payload.rowIndex,
    count: op.payload.rowCount,
  })

const applyInsertColumn: ApplyHandler<'INSERT_COLUMN'> = (workbook, op) =>
  applyStructural(workbook, op.createdAt, {
    label: 'INSERT_COLUMN',
    sheetId: op.payload.sheetId,
    axis: 'column',
    kind: 'insert',
    index: op.payload.columnIndex,
    count: op.payload.columnCount,
    restore: op.payload.restore,
  })

const applyDeleteColumn: ApplyHandler<'DELETE_COLUMN'> = (workbook, op) =>
  applyStructural(workbook, op.createdAt, {
    label: 'DELETE_COLUMN',
    sheetId: op.payload.sheetId,
    axis: 'column',
    kind: 'delete',
    index: op.payload.columnIndex,
    count: op.payload.columnCount,
  })

/** RESIZE_ROW / RESIZE_COLUMN: change the extent, dropping sizing and ranges past the new edge. */
function applyResize(workbook: Workbook, label: string, sheetId: string, axis: Axis, newCount: number): CellRef[] {
  assertPositiveInt(`${label}.new${axis === 'row' ? 'Row' : 'Column'}Count`, newCount)
  const sheet = getSheet(workbook, sheetId)
  let maxPopulated = -1
  for (const key of sheet.cells.keys()) {
    const coord = Number.parseInt(key.split(':')[axis === 'row' ? 0 : 1], 10)
    if (coord > maxPopulated) maxPopulated = coord
  }
  if (newCount <= maxPopulated) {
    throw new OperationError(
      `${label}.new${axis === 'row' ? 'Row' : 'Column'}Count (${newCount}) would strand populated cells at ${axis} ${maxPopulated} in sheet ${sheet.id}`,
    )
  }
  const sizes = axis === 'row' ? sheet.rowHeights : sheet.columnWidths
  const hidden = axis === 'row' ? sheet.hiddenRows : sheet.hiddenColumns
  for (const i of Array.from(sizes.keys())) if (i >= newCount) sizes.delete(i)
  for (const i of Array.from(hidden)) if (i >= newCount) hidden.delete(i)
  if (axis === 'row') {
    sheet.rowCount = newCount
    sheet.frozenRows = Math.min(sheet.frozenRows, newCount - 1)
  } else {
    sheet.columnCount = newCount
    sheet.frozenColumns = Math.min(sheet.frozenColumns, newCount - 1)
  }
  clampRangesForResize(workbook, sheet)
  return NO_REFS
}

// ── Sizing, visibility and frozen panes ────────────────────────────────

function applySize(
  workbook: Workbook,
  label: string,
  sheetId: string,
  axis: Axis,
  index: number,
  size: number | null,
): CellRef[] {
  const indexField = axis === 'row' ? 'rowIndex' : 'columnIndex'
  assertNonNegativeInt(`${label}.${indexField}`, index)
  if (axis === 'row') assertSizePx(`${label}.newHeight`, size, MIN_ROW_HEIGHT_PX, MAX_ROW_HEIGHT_PX)
  else assertSizePx(`${label}.newWidth`, size, MIN_COLUMN_WIDTH_PX, MAX_COLUMN_WIDTH_PX)
  const sheet = getSheet(workbook, sheetId)
  const extent = axis === 'row' ? sheet.rowCount : sheet.columnCount
  if (index >= extent) {
    throw new OperationError(`${label}.${indexField} (${index}) is outside sheet ${sheet.id} ${axis}Count ${extent}`)
  }
  const sizes = axis === 'row' ? sheet.rowHeights : sheet.columnWidths
  if (size === null) sizes.delete(index)
  else sizes.set(index, size)
  return NO_REFS
}

function applyHidden(
  workbook: Workbook,
  label: string,
  sheetId: string,
  axis: Axis,
  entries: Array<{ index: number; hidden: boolean }>,
  oldEntries: Array<{ index: number; hidden: boolean }>,
): CellRef[] {
  const sheet = getSheet(workbook, sheetId)
  const extent = axis === 'row' ? sheet.rowCount : sheet.columnCount
  assertHiddenEntries(`${label}.entries`, entries, extent)
  // Inverse metadata is replayed verbatim on undo — validate at append.
  assertHiddenEntries(`${label}.oldEntries`, oldEntries, extent)
  const next = new Set(axis === 'row' ? sheet.hiddenRows : sheet.hiddenColumns)
  for (const entry of entries) {
    if (entry.hidden) next.add(entry.index)
    else next.delete(entry.index)
  }
  if (next.size >= extent) {
    throw new OperationError(`${label} would hide every ${axis}; at least one ${axis} must remain visible`)
  }
  if (axis === 'row') sheet.hiddenRows = next
  else sheet.hiddenColumns = next
  return NO_REFS
}

const applySetFrozen: ApplyHandler<'SET_FROZEN'> = (workbook, op) => {
  const { newFrozenRows, newFrozenColumns } = op.payload
  assertNonNegativeInt('SET_FROZEN.newFrozenRows', newFrozenRows)
  assertNonNegativeInt('SET_FROZEN.newFrozenColumns', newFrozenColumns)
  const sheet = getSheet(workbook, op.payload.sheetId)
  if (newFrozenRows >= sheet.rowCount) {
    throw new OperationError(
      `SET_FROZEN.newFrozenRows (${newFrozenRows}) must be less than sheet rowCount ${sheet.rowCount}`,
    )
  }
  if (newFrozenColumns >= sheet.columnCount) {
    throw new OperationError(
      `SET_FROZEN.newFrozenColumns (${newFrozenColumns}) must be less than sheet columnCount ${sheet.columnCount}`,
    )
  }
  sheet.frozenRows = newFrozenRows
  sheet.frozenColumns = newFrozenColumns
  return NO_REFS
}

// ── Protection and named ranges ────────────────────────────────────────

const applySetProtectedRanges: ApplyHandler<'SET_PROTECTED_RANGES'> = (workbook, op) => {
  const sheet = getSheet(workbook, op.payload.sheetId)
  assertProtectedRanges('SET_PROTECTED_RANGES.newRanges', op.payload.newRanges)
  // oldRanges replay verbatim on undo — validate at append.
  assertProtectedRanges('SET_PROTECTED_RANGES.oldRanges', op.payload.oldRanges)
  for (const range of op.payload.newRanges) {
    if (range.endRow >= sheet.rowCount || range.endColumn >= sheet.columnCount) {
      throw new OperationError(
        `SET_PROTECTED_RANGES range ${range.id} exceeds sheet bounds ${sheet.rowCount}x${sheet.columnCount}`,
      )
    }
  }
  sheet.protectedRanges = op.payload.newRanges.map((r) => ({ ...r }))
  return NO_REFS
}

const applySetNamedRange: ApplyHandler<'SET_NAMED_RANGE'> = (workbook, op) => {
  const { name, oldEntry, newEntry } = op.payload
  if (typeof name !== 'string' || name.length === 0) {
    throw new OperationError('SET_NAMED_RANGE.name must be a non-empty string')
  }
  if (oldEntry === null && newEntry === null) {
    throw new OperationError('SET_NAMED_RANGE requires oldEntry or newEntry')
  }
  for (const [label, entry] of [
    ['oldEntry', oldEntry],
    ['newEntry', newEntry],
  ] as const) {
    if (entry === null) continue
    assertNamedRange(`SET_NAMED_RANGE.${label}`, entry)
    if (!sameName(entry.name, name)) {
      throw new OperationError(`SET_NAMED_RANGE.${label}.name "${entry.name}" does not match op name "${name}"`)
    }
  }
  const existingIdx = workbook.namedRanges.findIndex((n) => sameName(n.name, name))
  if (newEntry !== null) {
    const targetSheet = workbook.sheets.find((sh) => sh.id === newEntry.sheetId)
    if (!targetSheet) {
      throw new OperationError(`SET_NAMED_RANGE.newEntry references unknown sheet ${newEntry.sheetId}`)
    }
    if (
      newEntry.range !== null &&
      (newEntry.range.endRow >= targetSheet.rowCount || newEntry.range.endColumn >= targetSheet.columnCount)
    ) {
      throw new OperationError('SET_NAMED_RANGE.newEntry range exceeds sheet bounds')
    }
    const cloned: NamedRange = {
      name: newEntry.name,
      sheetId: newEntry.sheetId,
      range: newEntry.range === null ? null : { ...newEntry.range },
    }
    if (existingIdx >= 0) workbook.namedRanges[existingIdx] = cloned
    else workbook.namedRanges.push(cloned)
  } else if (existingIdx >= 0) {
    workbook.namedRanges.splice(existingIdx, 1)
  }
  // Formulas referencing the name change meaning — re-evaluate.
  return recalculateAllFormulas(workbook, op.createdAt)
}

// ── Snapshots ──────────────────────────────────────────────────────────

const applyCreateSnapshot: ApplyHandler<'CREATE_SNAPSHOT'> = (_workbook, op) => {
  // The op carries the materialized snapshot inline so the log is
  // self-contained; applying it changes no live state. Validate it so a
  // malformed snapshot cannot enter the log.
  validateSnapshot(op.payload.snapshot)
  return NO_REFS
}

const applyRestoreSnapshot: ApplyHandler<'RESTORE_SNAPSHOT'> = (workbook, op) => {
  // Replace live contents with the inline snapshot; applyOperation then sets
  // currentSequence to the op's sequence, so replay needs no back-reference
  // to an earlier CREATE_SNAPSHOT.
  const restored = deserializeWorkbook(op.payload.snapshot)
  if (restored.id !== workbook.id) {
    throw new OperationError(`RESTORE_SNAPSHOT workbook id mismatch: expected ${workbook.id}, got ${restored.id}`)
  }
  workbook.name = restored.name
  workbook.formatVersion = restored.formatVersion
  workbook.createdAt = restored.createdAt
  workbook.sheets = restored.sheets as Sheet[]
  // Named ranges are workbook state — dropping them would strand every
  // formula that uses them at #NAME?.
  workbook.namedRanges = restored.namedRanges
  return NO_REFS
}

/**
 * UNDO/REDO are markers: the builder expands them into concrete ops via
 * `invertOperation` before append. They stay in the log for traceability and
 * apply as no-ops.
 */
const applyMarker = (): CellRef[] => NO_REFS

/** One handler per operation type; the mapped type makes a missing type a compile error. */
const APPLY_HANDLERS: { [T in OperationType]: ApplyHandler<T> } = {
  CREATE_WORKBOOK: applyMarker,
  RENAME_WORKBOOK: applyRenameWorkbook,
  CREATE_SHEET: applyCreateSheet,
  RENAME_SHEET: applyRenameSheet,
  DELETE_SHEET: applyDeleteSheet,
  MOVE_SHEET: applyMoveSheet,
  SET_CELL_VALUE: applySetCellValue,
  CLEAR_CELL: applyClearCell,
  SET_CELL_STYLE: applySetCellStyle,
  SET_CELL_FORMAT: applySetCellFormat,
  INSERT_ROW: applyInsertRow,
  DELETE_ROW: applyDeleteRow,
  INSERT_COLUMN: applyInsertColumn,
  DELETE_COLUMN: applyDeleteColumn,
  RESIZE_ROW: (workbook, op) => applyResize(workbook, 'RESIZE_ROW', op.payload.sheetId, 'row', op.payload.newRowCount),
  RESIZE_COLUMN: (workbook, op) =>
    applyResize(workbook, 'RESIZE_COLUMN', op.payload.sheetId, 'column', op.payload.newColumnCount),
  SET_COLUMN_WIDTH: (workbook, op) =>
    applySize(workbook, 'SET_COLUMN_WIDTH', op.payload.sheetId, 'column', op.payload.columnIndex, op.payload.newWidth),
  SET_ROW_HEIGHT: (workbook, op) =>
    applySize(workbook, 'SET_ROW_HEIGHT', op.payload.sheetId, 'row', op.payload.rowIndex, op.payload.newHeight),
  SET_ROW_HIDDEN: (workbook, op) =>
    applyHidden(workbook, 'SET_ROW_HIDDEN', op.payload.sheetId, 'row', op.payload.entries, op.payload.oldEntries),
  SET_COLUMN_HIDDEN: (workbook, op) =>
    applyHidden(workbook, 'SET_COLUMN_HIDDEN', op.payload.sheetId, 'column', op.payload.entries, op.payload.oldEntries),
  SET_FROZEN: applySetFrozen,
  SET_PROTECTED_RANGES: applySetProtectedRanges,
  SET_NAMED_RANGE: applySetNamedRange,
  PASTE_RANGE: applyPasteRange,
  CLEAR_RANGE: applyClearRange,
  UNDO: applyMarker,
  REDO: applyMarker,
  CREATE_SNAPSHOT: applyCreateSnapshot,
  RESTORE_SNAPSHOT: applyRestoreSnapshot,
}
