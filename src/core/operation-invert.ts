import type { CellPayload, Operation, OperationOf, OperationType } from './operation-types.js'

/**
 * Build the operation that reverses `op`, or null when `op` cannot be
 * inverted (markers, snapshots, workbook creation, and deletes whose
 * builder did not capture the destroyed state).
 *
 * The inverse carries `sequence: 0` and `baseSequence: null`; the host sets
 * the sequence when it appends the inverse.
 */
export function invertOperation(op: Operation): Operation | null {
  const base: InverseBase = {
    operationId: `inv-${op.operationId}`,
    workbookId: op.workbookId,
    sequence: 0,
    baseSequence: null,
    actorId: op.actorId,
    clientOperationId: `inv-${op.clientOperationId}`,
    operationVersion: op.operationVersion,
    createdAt: op.createdAt,
  }
  const handler = INVERT_HANDLERS[op.operationType] as InvertHandler<OperationType> | undefined
  return handler ? handler(op as OperationOf<OperationType>, base) : null
}

type InverseBase = Omit<Operation, 'operationType' | 'payload'>
type InvertHandler<T extends OperationType> = (op: OperationOf<T>, base: InverseBase) => Operation | null

/** Build an op of type `T` from the shared inverse fields. */
function make<T extends OperationType>(
  base: InverseBase,
  operationType: T,
  payload: OperationOf<T>['payload'],
): Operation {
  return { ...base, operationType, payload } as Operation
}

function blankPayload(): CellPayload {
  return { rawValue: null, formula: null, computedValue: { kind: 'blank' }, styleId: null, style: null }
}

const INVERT_HANDLERS: { [T in OperationType]: InvertHandler<T> | null } = {
  CREATE_WORKBOOK: null,
  UNDO: null,
  REDO: null,
  CREATE_SNAPSHOT: null,
  RESTORE_SNAPSHOT: null,

  RENAME_WORKBOOK: (op, base) =>
    make(base, 'RENAME_WORKBOOK', { oldName: op.payload.newName, newName: op.payload.oldName }),

  // A plain create inverts to delete. (Restore-creates are themselves
  // inverses and never live on the undo stack.)
  CREATE_SHEET: (op, base) => make(base, 'DELETE_SHEET', { sheetId: op.payload.sheetId }),

  RENAME_SHEET: (op, base) =>
    make(base, 'RENAME_SHEET', {
      sheetId: op.payload.sheetId,
      oldName: op.payload.newName,
      newName: op.payload.oldName,
    }),

  // Ops whose builder did not capture the sheet's content cannot be undone.
  DELETE_SHEET: (op, base) =>
    op.payload.deletedSheet
      ? make(base, 'CREATE_SHEET', {
          sheetId: op.payload.sheetId,
          name: op.payload.deletedSheet.name,
          restore: op.payload.deletedSheet,
        })
      : null,

  MOVE_SHEET: (op, base) =>
    make(base, 'MOVE_SHEET', {
      sheetId: op.payload.sheetId,
      oldIndex: op.payload.newIndex,
      newIndex: op.payload.oldIndex,
    }),

  SET_CELL_VALUE: (op, base) =>
    make(base, 'SET_CELL_VALUE', {
      sheetId: op.payload.sheetId,
      address: op.payload.address,
      rawValue: op.payload.oldRawValue,
      formula: op.payload.oldFormula,
      computedValue: op.payload.oldComputedValue,
      oldRawValue: op.payload.rawValue,
      oldFormula: op.payload.formula,
      oldComputedValue: op.payload.computedValue,
    }),

  CLEAR_CELL: (op, base) => {
    const p = op.payload
    // With style/format captured, restore through a single-cell paste so
    // style and number format come back too.
    if (p.oldStyle !== undefined || p.oldNumberFormat !== undefined) {
      return make(base, 'PASTE_RANGE', {
        sheetId: p.sheetId,
        targetRow: p.address.row,
        targetColumn: p.address.column,
        cells: [
          {
            row: 0,
            column: 0,
            cell: {
              rawValue: p.oldRawValue,
              formula: p.oldFormula,
              computedValue: p.oldComputedValue,
              styleId: p.oldStyleId ?? null,
              style: p.oldStyle ?? null,
              numberFormat: p.oldNumberFormat ?? null,
            },
          },
        ],
        overwritten: [{ row: 0, column: 0, cell: null }],
      })
    }
    return make(base, 'SET_CELL_VALUE', {
      sheetId: p.sheetId,
      address: p.address,
      rawValue: p.oldRawValue,
      formula: p.oldFormula,
      computedValue: p.oldComputedValue,
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    })
  },

  SET_CELL_STYLE: (op, base) =>
    make(base, 'SET_CELL_STYLE', {
      sheetId: op.payload.sheetId,
      address: op.payload.address,
      oldStyleId: op.payload.newStyleId,
      newStyleId: op.payload.oldStyleId,
      ...(op.payload.newStyle !== undefined || op.payload.oldStyle !== undefined
        ? { oldStyle: op.payload.newStyle ?? null, newStyle: op.payload.oldStyle ?? null }
        : {}),
    }),

  SET_CELL_FORMAT: (op, base) =>
    make(base, 'SET_CELL_FORMAT', {
      sheetId: op.payload.sheetId,
      address: op.payload.address,
      oldFormat: op.payload.newFormat,
      newFormat: op.payload.oldFormat,
    }),

  // Inserted rows/columns are blank; deleting them is lossless.
  INSERT_ROW: (op, base) =>
    make(base, 'DELETE_ROW', {
      sheetId: op.payload.sheetId,
      rowIndex: op.payload.rowIndex,
      rowCount: op.payload.rowCount,
      deletedCells: [],
      refLossFormulas: [],
    }),

  INSERT_COLUMN: (op, base) =>
    make(base, 'DELETE_COLUMN', {
      sheetId: op.payload.sheetId,
      columnIndex: op.payload.columnIndex,
      columnCount: op.payload.columnCount,
      deletedCells: [],
      refLossFormulas: [],
    }),

  // A delete is invertible only when its builder captured the destroyed
  // state: `refLossFormulas` present, possibly empty. An op without it is
  // indistinguishable from a delete of an empty band, so it is not undoable.
  DELETE_ROW: (op, base) =>
    op.payload.refLossFormulas === undefined
      ? null
      : make(base, 'INSERT_ROW', {
          sheetId: op.payload.sheetId,
          rowIndex: op.payload.rowIndex,
          rowCount: op.payload.rowCount,
          restore: { deletedCells: op.payload.deletedCells, refLossFormulas: op.payload.refLossFormulas },
        }),

  DELETE_COLUMN: (op, base) =>
    op.payload.refLossFormulas === undefined
      ? null
      : make(base, 'INSERT_COLUMN', {
          sheetId: op.payload.sheetId,
          columnIndex: op.payload.columnIndex,
          columnCount: op.payload.columnCount,
          restore: { deletedCells: op.payload.deletedCells, refLossFormulas: op.payload.refLossFormulas },
        }),

  RESIZE_ROW: (op, base) =>
    make(base, 'RESIZE_ROW', {
      sheetId: op.payload.sheetId,
      oldRowCount: op.payload.newRowCount,
      newRowCount: op.payload.oldRowCount,
    }),

  RESIZE_COLUMN: (op, base) =>
    make(base, 'RESIZE_COLUMN', {
      sheetId: op.payload.sheetId,
      oldColumnCount: op.payload.newColumnCount,
      newColumnCount: op.payload.oldColumnCount,
    }),

  SET_COLUMN_WIDTH: (op, base) =>
    make(base, 'SET_COLUMN_WIDTH', {
      sheetId: op.payload.sheetId,
      columnIndex: op.payload.columnIndex,
      oldWidth: op.payload.newWidth,
      newWidth: op.payload.oldWidth,
    }),

  SET_ROW_HEIGHT: (op, base) =>
    make(base, 'SET_ROW_HEIGHT', {
      sheetId: op.payload.sheetId,
      rowIndex: op.payload.rowIndex,
      oldHeight: op.payload.newHeight,
      newHeight: op.payload.oldHeight,
    }),

  SET_ROW_HIDDEN: (op, base) =>
    make(base, 'SET_ROW_HIDDEN', {
      sheetId: op.payload.sheetId,
      entries: op.payload.oldEntries,
      oldEntries: op.payload.entries,
    }),

  SET_COLUMN_HIDDEN: (op, base) =>
    make(base, 'SET_COLUMN_HIDDEN', {
      sheetId: op.payload.sheetId,
      entries: op.payload.oldEntries,
      oldEntries: op.payload.entries,
    }),

  SET_FROZEN: (op, base) =>
    make(base, 'SET_FROZEN', {
      sheetId: op.payload.sheetId,
      oldFrozenRows: op.payload.newFrozenRows,
      oldFrozenColumns: op.payload.newFrozenColumns,
      newFrozenRows: op.payload.oldFrozenRows,
      newFrozenColumns: op.payload.oldFrozenColumns,
    }),

  SET_PROTECTED_RANGES: (op, base) =>
    make(base, 'SET_PROTECTED_RANGES', {
      sheetId: op.payload.sheetId,
      oldRanges: op.payload.newRanges,
      newRanges: op.payload.oldRanges,
    }),

  SET_NAMED_RANGE: (op, base) =>
    make(base, 'SET_NAMED_RANGE', {
      name: op.payload.name,
      oldEntry: op.payload.newEntry,
      newEntry: op.payload.oldEntry,
    }),

  // Restore the overwritten state. Previously-empty targets invert to blank
  // payloads, which PASTE_RANGE clears (exact round-trip).
  PASTE_RANGE: (op, base) =>
    op.payload.overwritten.length === 0
      ? null
      : make(base, 'PASTE_RANGE', {
          sheetId: op.payload.sheetId,
          targetRow: op.payload.targetRow,
          targetColumn: op.payload.targetColumn,
          cells: op.payload.overwritten.map((entry) => ({
            row: entry.row,
            column: entry.column,
            cell: entry.cell ?? blankPayload(),
          })),
          overwritten: op.payload.cells.map((entry) => ({ row: entry.row, column: entry.column, cell: entry.cell })),
        }),

  // clearedCells carry ABSOLUTE coordinates; paste entries are relative to
  // the target.
  CLEAR_RANGE: (op, base) =>
    op.payload.clearedCells.length === 0
      ? null
      : make(base, 'PASTE_RANGE', {
          sheetId: op.payload.sheetId,
          targetRow: op.payload.startRow,
          targetColumn: op.payload.startColumn,
          cells: op.payload.clearedCells.map((entry) => ({
            row: entry.row - op.payload.startRow,
            column: entry.column - op.payload.startColumn,
            cell: entry.cell,
          })),
          overwritten: [],
        }),
}
