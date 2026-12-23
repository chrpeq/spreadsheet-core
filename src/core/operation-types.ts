import type { CellAddress } from './address.js'
import type { CellStyle, CellValue, NamedRange, ProtectedRange, Workbook } from './workbook.js'
import type { ReadableWorkbookSnapshot } from './serialize.js'
import type { CellRef } from './formula/dependency.js'

/**
 * Operation types and payload shapes. `operation-apply.ts` applies them,
 * `operation-invert.ts` builds their inverses; `operation.ts` re-exports all
 * three.
 */

export type OperationType =
  | 'CREATE_WORKBOOK'
  | 'RENAME_WORKBOOK'
  | 'CREATE_SHEET'
  | 'RENAME_SHEET'
  | 'DELETE_SHEET'
  | 'MOVE_SHEET'
  | 'SET_CELL_VALUE'
  | 'CLEAR_CELL'
  | 'SET_CELL_STYLE'
  | 'SET_CELL_FORMAT'
  | 'INSERT_ROW'
  | 'DELETE_ROW'
  | 'INSERT_COLUMN'
  | 'DELETE_COLUMN'
  | 'RESIZE_ROW'
  | 'RESIZE_COLUMN'
  | 'SET_COLUMN_WIDTH'
  | 'SET_ROW_HEIGHT'
  | 'SET_ROW_HIDDEN'
  | 'SET_COLUMN_HIDDEN'
  | 'SET_FROZEN'
  | 'SET_PROTECTED_RANGES'
  | 'SET_NAMED_RANGE'
  | 'PASTE_RANGE'
  | 'CLEAR_RANGE'
  | 'UNDO'
  | 'REDO'
  | 'CREATE_SNAPSHOT'
  | 'RESTORE_SNAPSHOT'

export const OPERATION_TYPES: readonly OperationType[] = [
  'CREATE_WORKBOOK',
  'RENAME_WORKBOOK',
  'CREATE_SHEET',
  'RENAME_SHEET',
  'DELETE_SHEET',
  'MOVE_SHEET',
  'SET_CELL_VALUE',
  'CLEAR_CELL',
  'SET_CELL_STYLE',
  'SET_CELL_FORMAT',
  'INSERT_ROW',
  'DELETE_ROW',
  'INSERT_COLUMN',
  'DELETE_COLUMN',
  'RESIZE_ROW',
  'RESIZE_COLUMN',
  'SET_COLUMN_WIDTH',
  'SET_ROW_HEIGHT',
  'SET_ROW_HIDDEN',
  'SET_COLUMN_HIDDEN',
  'SET_FROZEN',
  'SET_PROTECTED_RANGES',
  'SET_NAMED_RANGE',
  'PASTE_RANGE',
  'CLEAR_RANGE',
  'UNDO',
  'REDO',
  'CREATE_SNAPSHOT',
  'RESTORE_SNAPSHOT',
] as const

type BaseOp<T extends OperationType, P> = {
  operationId: string
  workbookId: string
  sequence: number
  baseSequence: number | null
  actorId: string
  clientOperationId: string
  operationType: T
  operationVersion: number
  /**
   * `derived: true` marks machinery ops (recalc fan-out, undo inverse/replay
   * clones, import riders) — not individual user gestures. Undo-stack
   * rebuilds from the log skip them. Ignored by apply/replay.
   *
   * Trust model: the flag is asserted by whoever builds the op and is stored
   * as-is. Its only consumer is that actor's own undo-stack rebuild — stacks
   * are per-actor, so marking one's own edit `derived` merely hides it from
   * one's own undo history. It can never affect another actor's stacks,
   * applied state, or replay — apply/replay ignore the flag entirely.
   */
  payload: P & { derived?: boolean }
  createdAt: string
}

export type CreateWorkbookOp = BaseOp<
  'CREATE_WORKBOOK',
  { name: string; initialSheetId: string; initialSheetName: string }
>
export type RenameWorkbookOp = BaseOp<'RENAME_WORKBOOK', { oldName: string; newName: string }>
/** Captured sheet content for DELETE_SHEET inversion. */
export type SheetRestorePayload = {
  name: string
  index: number
  rowCount: number
  columnCount: number
  columnWidths?: Array<{ index: number; width: number }>
  rowHeights?: Array<{ index: number; height: number }>
  hiddenRows?: number[]
  hiddenColumns?: number[]
  frozenRows?: number
  frozenColumns?: number
  /** Protection state captured with the sheet. */
  protectedRanges?: ProtectedRange[]
  /**
   * Named ranges that pointed into the deleted sheet (captured
   * with their pre-delete spans). On restore, an entry is re-established only
   * if the name is currently absent or still #REF!-nulled — a name redefined
   * in the interim wins (deterministic on replay: state-conditional only on
   * workbook state, never wall-clock).
   */
  namedRanges?: NamedRange[]
  cells: Array<{ row: number; column: number; cell: CellPayload & { numberFormat?: string | null } }>
}

export type CreateSheetOp = BaseOp<
  'CREATE_SHEET',
  {
    sheetId: string
    name: string
    /**
     * When present (undo of DELETE_SHEET), the sheet is recreated
     * with this content/sizing at its original index instead of blank-at-end.
     */
    restore?: SheetRestorePayload
  }
>
export type RenameSheetOp = BaseOp<'RENAME_SHEET', { sheetId: string; oldName: string; newName: string }>
export type DeleteSheetOp = BaseOp<
  'DELETE_SHEET',
  {
    sheetId: string
    /**
     * Captured by the op builder so the op is invertible. Optional: ops
     * without it replay unchanged but cannot be undone.
     */
    deletedSheet?: SheetRestorePayload
  }
>
export type MoveSheetOp = BaseOp<'MOVE_SHEET', { sheetId: string; oldIndex: number; newIndex: number }>
export type SetCellValueOp = BaseOp<
  'SET_CELL_VALUE',
  {
    sheetId: string
    address: CellAddress
    rawValue: string | null
    formula: string | null
    computedValue: CellValue
    oldRawValue: string | null
    oldFormula: string | null
    oldComputedValue: CellValue
  }
>
export type ClearCellOp = BaseOp<
  'CLEAR_CELL',
  {
    sheetId: string
    address: CellAddress
    oldRawValue: string | null
    oldFormula: string | null
    oldComputedValue: CellValue
    /** Full-fidelity capture so undo restores styling. Optional; older ops omit it. */
    oldStyleId?: string | null
    oldStyle?: CellStyle | null
    oldNumberFormat?: string | null
  }
>
export type SetCellStyleOp = BaseOp<
  'SET_CELL_STYLE',
  {
    sheetId: string
    address: CellAddress
    oldStyleId: string | null
    newStyleId: string | null
    /**
     * Rich style payload. Optional: ops that carry only styleIds replay
     * unchanged. `undefined` =
     * leave `cell.style` untouched; `null` = clear it.
     */
    oldStyle?: CellStyle | null
    newStyle?: CellStyle | null
  }
>
export type SetCellFormatOp = BaseOp<
  'SET_CELL_FORMAT',
  { sheetId: string; address: CellAddress; oldFormat: string | null; newFormat: string | null }
>
export type ResizeRowOp = BaseOp<'RESIZE_ROW', { sheetId: string; oldRowCount: number; newRowCount: number }>
export type ResizeColumnOp = BaseOp<
  'RESIZE_COLUMN',
  { sheetId: string; oldColumnCount: number; newColumnCount: number }
>

/**
 * Sizing ops. Width/height are integer px; null = reset to default
 * (DEFAULT_COLUMN_WIDTH_PX / DEFAULT_ROW_HEIGHT_PX). Distinct from
 * RESIZE_ROW/RESIZE_COLUMN, which change the sheet's total extent.
 */
export type SetColumnWidthOp = BaseOp<
  'SET_COLUMN_WIDTH',
  { sheetId: string; columnIndex: number; oldWidth: number | null; newWidth: number | null }
>
export type SetRowHeightOp = BaseOp<
  'SET_ROW_HEIGHT',
  { sheetId: string; rowIndex: number; oldHeight: number | null; newHeight: number | null }
>

export type HiddenEntry = { index: number; hidden: boolean }

/**
 * Hide/unhide carries explicit per-index entries plus the prior state so the
 * op is self-inverting (swap entries/oldEntries). Hidden is a flag — widths
 * and heights are preserved across hide/unhide cycles.
 */
export type SetRowHiddenOp = BaseOp<
  'SET_ROW_HIDDEN',
  { sheetId: string; entries: HiddenEntry[]; oldEntries: HiddenEntry[] }
>
export type SetColumnHiddenOp = BaseOp<
  'SET_COLUMN_HIDDEN',
  { sheetId: string; entries: HiddenEntry[]; oldEntries: HiddenEntry[] }
>

export type SetFrozenOp = BaseOp<
  'SET_FROZEN',
  {
    sheetId: string
    oldFrozenRows: number
    oldFrozenColumns: number
    newFrozenRows: number
    newFrozenColumns: number
  }
>

export type CellPayload = {
  rawValue: string | null
  formula: string | null
  computedValue: CellValue
  styleId: string | null
  /** Optional; payloads that predate rich styles omit it. */
  style?: CellStyle | null
  /**
   * Optional: captures the cell's number format so clear/paste undo
   * restores it. `undefined` = paste preserves the target's format.
   */
  numberFormat?: string | null
}

/**
 * Pre-delete formula texts captured for cells whose references point INTO a
 * deleted band (they get rewritten to #REF!, which is irreversible without
 * capture). Coordinates are PRE-delete; the inverse INSERT restores them
 * after shifting. Captured by the op builder (see `captureDeleteState`).
 */
export type RefLossEntry = { sheetId: string; row: number; column: number; formula: string; rawValue: string | null }

export type StructuralRestore = {
  /** Cells that lived in the deleted band, at their pre-delete coordinates. */
  deletedCells: Array<{ row: number; column: number; cell: CellPayload & { numberFormat?: string | null } }>
  /** Formulas (workbook-wide) that lose references into the band. */
  refLossFormulas?: RefLossEntry[]
}

export type InsertRowOp = BaseOp<
  'INSERT_ROW',
  {
    sheetId: string
    rowIndex: number
    rowCount: number
    /** Present only on undo-of-delete ops — restores band content + #REF!-lost formulas after the shift. */
    restore?: StructuralRestore
  }
>
export type DeleteRowOp = BaseOp<
  'DELETE_ROW',
  {
    sheetId: string
    rowIndex: number
    rowCount: number
    deletedCells: Array<{ row: number; column: number; cell: CellPayload & { numberFormat?: string | null } }>
    refLossFormulas?: RefLossEntry[]
  }
>
export type InsertColumnOp = BaseOp<
  'INSERT_COLUMN',
  {
    sheetId: string
    columnIndex: number
    columnCount: number
    restore?: StructuralRestore
  }
>
export type DeleteColumnOp = BaseOp<
  'DELETE_COLUMN',
  {
    sheetId: string
    columnIndex: number
    columnCount: number
    deletedCells: Array<{ row: number; column: number; cell: CellPayload & { numberFormat?: string | null } }>
    refLossFormulas?: RefLossEntry[]
  }
>

/**
 * Declaratively replace a sheet's protection state. Who may append this op
 * is the host's decision — core apply never checks permissions, so replay
 * stays deterministic.
 */
export type SetProtectedRangesOp = BaseOp<
  'SET_PROTECTED_RANGES',
  {
    sheetId: string
    oldRanges: ProtectedRange[]
    newRanges: ProtectedRange[]
  }
>

/**
 * Create (oldEntry null), redefine, or delete (newEntry null) a
 * workbook-scoped named range. `name` is the case-insensitive key; both
 * entries, when present, must carry that name.
 */
export type SetNamedRangeOp = BaseOp<
  'SET_NAMED_RANGE',
  {
    name: string
    oldEntry: NamedRange | null
    newEntry: NamedRange | null
  }
>

export type PasteRangeOp = BaseOp<
  'PASTE_RANGE',
  {
    sheetId: string
    targetRow: number
    targetColumn: number
    cells: Array<{ row: number; column: number; cell: CellPayload }>
    overwritten: Array<{ row: number; column: number; cell: CellPayload | null }>
  }
>

export type ClearRangeOp = BaseOp<
  'CLEAR_RANGE',
  {
    sheetId: string
    startRow: number
    endRow: number
    startColumn: number
    endColumn: number
    clearedCells: Array<{ row: number; column: number; cell: CellPayload }>
  }
>

export type UndoOp = BaseOp<'UNDO', { targetOperationId: string }>
export type RedoOp = BaseOp<'REDO', { targetOperationId: string }>

export type CreateSnapshotOp = BaseOp<
  'CREATE_SNAPSHOT',
  { snapshotId: string; reason: string; snapshot: ReadableWorkbookSnapshot }
>
export type RestoreSnapshotOp = BaseOp<'RESTORE_SNAPSHOT', { snapshotId: string; snapshot: ReadableWorkbookSnapshot }>

export type Operation =
  | CreateWorkbookOp
  | RenameWorkbookOp
  | CreateSheetOp
  | RenameSheetOp
  | DeleteSheetOp
  | MoveSheetOp
  | SetCellValueOp
  | ClearCellOp
  | SetCellStyleOp
  | SetCellFormatOp
  | InsertRowOp
  | DeleteRowOp
  | InsertColumnOp
  | DeleteColumnOp
  | ResizeRowOp
  | ResizeColumnOp
  | SetColumnWidthOp
  | SetRowHeightOp
  | SetRowHiddenOp
  | SetColumnHiddenOp
  | SetFrozenOp
  | SetProtectedRangesOp
  | SetNamedRangeOp
  | PasteRangeOp
  | ClearRangeOp
  | UndoOp
  | RedoOp
  | CreateSnapshotOp
  | RestoreSnapshotOp

export type AppendResult = {
  workbook: Workbook
  appliedSequence: number
  /**
   * Cells whose computed value changed via recalculation during this apply,
   * so a host that stores cells separately can persist exactly these.
   */
  recalculatedRefs: CellRef[]
}

/** The operation of one `operationType`, e.g. `OperationOf<'SET_CELL_VALUE'>`. */
export type OperationOf<T extends OperationType> = Extract<Operation, { operationType: T }>

/**
 * Why `applyOperation` refused an op. `INVALID_OPERATION` covers every
 * payload or state rejection (bounds, shapes, unknown sheet, duplicate name,
 * malformed snapshot); the sequence codes let a host tell a retryable
 * ordering conflict from a bad op.
 */
export type OperationErrorCode = 'WORKBOOK_MISMATCH' | 'OUT_OF_ORDER' | 'STALE_BASE_SEQUENCE' | 'INVALID_OPERATION'

/**
 * The only error `applyOperation` throws. Validation errors raised by the
 * model or snapshot layers (`WorkbookError`, `SerializeError`, …) are wrapped
 * and kept as `cause`.
 */
export class OperationError extends Error {
  readonly code: OperationErrorCode

  constructor(message: string, options: { code?: OperationErrorCode; cause?: unknown } = {}) {
    super(message, options.cause === undefined ? undefined : { cause: options.cause })
    this.name = 'OperationError'
    this.code = options.code ?? 'INVALID_OPERATION'
  }
}
