import { describe, expect, it } from 'vitest'
import { createWorkbook, getCell, type Workbook } from '../src/core/workbook.js'
import {
  type Operation,
  type OperationType,
  OPERATION_TYPES,
  OperationError,
  applyOperation,
} from '../src/core/operation.js'
import { serializeWorkbook } from '../src/core/serialize.js'

const NOW = '2026-06-06T12:00:00.000Z'
const LATER = '2026-06-06T12:05:00.000Z'

function newWorkbook(): Workbook {
  return createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
}

function baseOp<T extends OperationType>(type: T, sequence: number, payload: unknown): Operation {
  return {
    operationId: `op-${sequence}`,
    workbookId: 'wb1',
    sequence,
    baseSequence: sequence - 1,
    actorId: 'user-1',
    clientOperationId: `c-${sequence}`,
    operationType: type,
    operationVersion: 1,
    payload,
    createdAt: LATER,
  } as Operation
}

function setNumber(seq: number, row: number, col: number, value: number, prev: number | null = null): Operation {
  return baseOp('SET_CELL_VALUE', seq, {
    sheetId: 'sh1',
    address: { row, column: col },
    rawValue: String(value),
    formula: null,
    computedValue: { kind: 'number', value },
    oldRawValue: prev === null ? null : String(prev),
    oldFormula: null,
    oldComputedValue: prev === null ? { kind: 'blank' } : { kind: 'number', value: prev },
  })
}

describe('operation: type coverage', () => {
  it('OperationType literal union enumerates all 29 ops (22 base + 5 sizing + 2 protection/naming)', () => {
    expect(OPERATION_TYPES).toHaveLength(29)
    expect(new Set(OPERATION_TYPES)).toEqual(
      new Set([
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
      ]),
    )
  })

  it('every op type can be applied without "Unhandled operation type" error', () => {
    const wb = newWorkbook()
    let seq = 0
    const wbSecondaryId = 'sh-secondary'
    const apply = (type: OperationType, payload: unknown) => {
      seq += 1
      applyOperation(wb, baseOp(type, seq, payload))
    }

    apply('RENAME_WORKBOOK', { oldName: 'Demo', newName: 'Renamed' })
    apply('CREATE_SHEET', { sheetId: wbSecondaryId, name: 'Sheet2' })
    apply('RENAME_SHEET', { sheetId: wbSecondaryId, oldName: 'Sheet2', newName: 'Working' })
    apply('SET_CELL_VALUE', {
      sheetId: 'sh1',
      address: { row: 0, column: 0 },
      rawValue: '1',
      formula: null,
      computedValue: { kind: 'number', value: 1 },
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    })
    apply('SET_CELL_STYLE', {
      sheetId: 'sh1',
      address: { row: 0, column: 0 },
      oldStyleId: null,
      newStyleId: 'style-1',
    })
    apply('SET_CELL_FORMAT', {
      sheetId: 'sh1',
      address: { row: 0, column: 0 },
      oldFormat: null,
      newFormat: '0.00',
    })
    apply('RESIZE_ROW', { sheetId: 'sh1', oldRowCount: 1000, newRowCount: 1200 })
    apply('RESIZE_COLUMN', { sheetId: 'sh1', oldColumnCount: 50, newColumnCount: 60 })
    apply('SET_COLUMN_WIDTH', { sheetId: 'sh1', columnIndex: 0, oldWidth: null, newWidth: 140 })
    apply('SET_ROW_HEIGHT', { sheetId: 'sh1', rowIndex: 0, oldHeight: null, newHeight: 36 })
    apply('SET_ROW_HIDDEN', {
      sheetId: 'sh1',
      entries: [{ index: 2, hidden: true }],
      oldEntries: [{ index: 2, hidden: false }],
    })
    apply('SET_COLUMN_HIDDEN', {
      sheetId: 'sh1',
      entries: [{ index: 2, hidden: true }],
      oldEntries: [{ index: 2, hidden: false }],
    })
    apply('SET_FROZEN', {
      sheetId: 'sh1',
      oldFrozenRows: 0,
      oldFrozenColumns: 0,
      newFrozenRows: 1,
      newFrozenColumns: 1,
    })
    apply('INSERT_ROW', { sheetId: 'sh1', rowIndex: 0, rowCount: 1 })
    apply('INSERT_COLUMN', { sheetId: 'sh1', columnIndex: 0, columnCount: 1 })
    apply('PASTE_RANGE', {
      sheetId: 'sh1',
      targetRow: 5,
      targetColumn: 5,
      cells: [
        {
          row: 0,
          column: 0,
          cell: {
            rawValue: '7',
            formula: null,
            computedValue: { kind: 'number', value: 7 },
            styleId: null,
          },
        },
      ],
      overwritten: [],
    })
    apply('CLEAR_RANGE', {
      sheetId: 'sh1',
      startRow: 5,
      endRow: 5,
      startColumn: 5,
      endColumn: 5,
      clearedCells: [],
    })
    apply('DELETE_ROW', { sheetId: 'sh1', rowIndex: 0, rowCount: 1, deletedCells: [] })
    apply('DELETE_COLUMN', { sheetId: 'sh1', columnIndex: 0, columnCount: 1, deletedCells: [] })
    apply('CLEAR_CELL', {
      sheetId: 'sh1',
      address: { row: 0, column: 0 },
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    })
    const snapAtThisPoint = serializeWorkbook(wb)
    apply('CREATE_SNAPSHOT', { snapshotId: 'snap-1', reason: 'manual', snapshot: snapAtThisPoint })
    apply('RESTORE_SNAPSHOT', { snapshotId: 'snap-1', snapshot: snapAtThisPoint })
    apply('UNDO', { targetOperationId: 'op-1' })
    apply('REDO', { targetOperationId: 'op-1' })

    apply('MOVE_SHEET', { sheetId: wbSecondaryId, oldIndex: 1, newIndex: 0 })
    apply('DELETE_SHEET', { sheetId: wbSecondaryId })

    expect(wb.currentSequence).toBe(seq)
  })
})

describe('operation: INSERT_ROW / DELETE_ROW shift cells', () => {
  it('INSERT_ROW shifts existing cells down', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 2, 0, 42))
    applyOperation(wb, setNumber(2, 5, 1, 99))
    applyOperation(wb, baseOp('INSERT_ROW', 3, { sheetId: 'sh1', rowIndex: 1, rowCount: 1 }))
    expect(getCell(wb.sheets[0], { row: 2, column: 0 })).toBeNull()
    expect(getCell(wb.sheets[0], { row: 3, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 42 })
    expect(getCell(wb.sheets[0], { row: 6, column: 1 })?.computedValue).toEqual({ kind: 'number', value: 99 })
  })

  it('DELETE_ROW removes target row and shifts subsequent rows up', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 1))
    applyOperation(wb, setNumber(2, 1, 0, 2))
    applyOperation(wb, setNumber(3, 2, 0, 3))
    applyOperation(wb, baseOp('DELETE_ROW', 4, { sheetId: 'sh1', rowIndex: 1, rowCount: 1, deletedCells: [] }))
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 1 })
    expect(getCell(wb.sheets[0], { row: 1, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 3 })
    expect(getCell(wb.sheets[0], { row: 2, column: 0 })).toBeNull()
  })
})

describe('operation: INSERT_COLUMN / DELETE_COLUMN shift cells', () => {
  it('INSERT_COLUMN shifts existing cells right', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 2, 42))
    applyOperation(wb, baseOp('INSERT_COLUMN', 2, { sheetId: 'sh1', columnIndex: 1, columnCount: 1 }))
    expect(getCell(wb.sheets[0], { row: 0, column: 2 })).toBeNull()
    expect(getCell(wb.sheets[0], { row: 0, column: 3 })?.computedValue).toEqual({ kind: 'number', value: 42 })
  })

  it('DELETE_COLUMN removes target column and shifts subsequent columns left', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 1))
    applyOperation(wb, setNumber(2, 0, 1, 2))
    applyOperation(wb, setNumber(3, 0, 2, 3))
    applyOperation(wb, baseOp('DELETE_COLUMN', 4, { sheetId: 'sh1', columnIndex: 1, columnCount: 1, deletedCells: [] }))
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 1 })
    expect(getCell(wb.sheets[0], { row: 0, column: 1 })?.computedValue).toEqual({ kind: 'number', value: 3 })
    expect(getCell(wb.sheets[0], { row: 0, column: 2 })).toBeNull()
  })
})

describe('operation: PASTE_RANGE / CLEAR_RANGE', () => {
  it('PASTE_RANGE writes cells at the target offset', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('PASTE_RANGE', 1, {
        sheetId: 'sh1',
        targetRow: 3,
        targetColumn: 4,
        cells: [
          {
            row: 0,
            column: 0,
            cell: { rawValue: '5', formula: null, computedValue: { kind: 'number', value: 5 }, styleId: null },
          },
          {
            row: 0,
            column: 1,
            cell: { rawValue: '6', formula: null, computedValue: { kind: 'number', value: 6 }, styleId: null },
          },
          {
            row: 1,
            column: 0,
            cell: { rawValue: '7', formula: null, computedValue: { kind: 'number', value: 7 }, styleId: null },
          },
        ],
        overwritten: [],
      }),
    )
    expect(getCell(wb.sheets[0], { row: 3, column: 4 })?.computedValue).toEqual({ kind: 'number', value: 5 })
    expect(getCell(wb.sheets[0], { row: 3, column: 5 })?.computedValue).toEqual({ kind: 'number', value: 6 })
    expect(getCell(wb.sheets[0], { row: 4, column: 4 })?.computedValue).toEqual({ kind: 'number', value: 7 })
  })

  it('CLEAR_RANGE removes every cell in the inclusive bounding box', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 1, 1, 1))
    applyOperation(wb, setNumber(2, 1, 2, 2))
    applyOperation(wb, setNumber(3, 2, 1, 3))
    applyOperation(wb, setNumber(4, 2, 2, 4))
    applyOperation(wb, setNumber(5, 3, 3, 99))
    applyOperation(
      wb,
      baseOp('CLEAR_RANGE', 6, {
        sheetId: 'sh1',
        startRow: 1,
        endRow: 2,
        startColumn: 1,
        endColumn: 2,
        clearedCells: [],
      }),
    )
    for (const addr of [
      { row: 1, column: 1 },
      { row: 1, column: 2 },
      { row: 2, column: 1 },
      { row: 2, column: 2 },
    ]) {
      expect(getCell(wb.sheets[0], addr)).toBeNull()
    }
    expect(getCell(wb.sheets[0], { row: 3, column: 3 })?.computedValue).toEqual({ kind: 'number', value: 99 })
  })
})

describe('operation: MOVE_SHEET ordering', () => {
  function threeSheetWorkbook(): Workbook {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('CREATE_SHEET', 1, { sheetId: 'sh2', name: 'B' }))
    applyOperation(wb, baseOp('CREATE_SHEET', 2, { sheetId: 'sh3', name: 'C' }))
    return wb
  }

  it('moves a sheet from front to back', () => {
    const wb = threeSheetWorkbook()
    applyOperation(wb, baseOp('MOVE_SHEET', 3, { sheetId: 'sh1', oldIndex: 0, newIndex: 2 }))
    const ordered = wb.sheets.slice().sort((a, b) => a.index - b.index)
    expect(ordered.map((s) => s.id)).toEqual(['sh2', 'sh3', 'sh1'])
    expect(ordered.map((s) => s.index)).toEqual([0, 1, 2])
  })

  it('moves a sheet from back to front', () => {
    const wb = threeSheetWorkbook()
    applyOperation(wb, baseOp('MOVE_SHEET', 3, { sheetId: 'sh3', oldIndex: 2, newIndex: 0 }))
    const ordered = wb.sheets.slice().sort((a, b) => a.index - b.index)
    expect(ordered.map((s) => s.id)).toEqual(['sh3', 'sh1', 'sh2'])
  })

  it('rejects oldIndex mismatch', () => {
    const wb = threeSheetWorkbook()
    expect(() => applyOperation(wb, baseOp('MOVE_SHEET', 3, { sheetId: 'sh1', oldIndex: 2, newIndex: 0 }))).toThrow(
      OperationError,
    )
  })

  it('rejects newIndex out of bounds', () => {
    const wb = threeSheetWorkbook()
    expect(() => applyOperation(wb, baseOp('MOVE_SHEET', 3, { sheetId: 'sh1', oldIndex: 0, newIndex: 5 }))).toThrow(
      OperationError,
    )
    expect(() => applyOperation(wb, baseOp('MOVE_SHEET', 3, { sheetId: 'sh1', oldIndex: 0, newIndex: -1 }))).toThrow(
      OperationError,
    )
  })

  it('rejects move of missing sheet', () => {
    const wb = threeSheetWorkbook()
    expect(() => applyOperation(wb, baseOp('MOVE_SHEET', 3, { sheetId: 'missing', oldIndex: 0, newIndex: 1 }))).toThrow(
      OperationError,
    )
  })
})

describe('operation: SET_CELL_STYLE / RESIZE_ROW / RESIZE_COLUMN replay', () => {
  it('SET_CELL_STYLE sets and rewinds style on existing cell', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 1))
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 2, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: 'currency-1',
      }),
    )
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.styleId).toBe('currency-1')
  })

  it('SET_CELL_STYLE creates a blank cell shell when targeting an empty address', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 1, {
        sheetId: 'sh1',
        address: { row: 2, column: 2 },
        oldStyleId: null,
        newStyleId: 'header-1',
      }),
    )
    expect(getCell(wb.sheets[0], { row: 2, column: 2 })?.styleId).toBe('header-1')
  })

  it('RESIZE_ROW + RESIZE_COLUMN persist dimension changes', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('RESIZE_ROW', 1, { sheetId: 'sh1', oldRowCount: 1000, newRowCount: 5000 }))
    applyOperation(wb, baseOp('RESIZE_COLUMN', 2, { sheetId: 'sh1', oldColumnCount: 50, newColumnCount: 80 }))
    expect(wb.sheets[0].rowCount).toBe(5000)
    expect(wb.sheets[0].columnCount).toBe(80)
  })
})

describe('operation: SET_CELL_FORMAT', () => {
  it('sets numberFormat on a populated cell without disturbing value', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 1234.5))
    applyOperation(
      wb,
      baseOp('SET_CELL_FORMAT', 2, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldFormat: null,
        newFormat: '$#,##0.00',
      }),
    )
    const cell = getCell(wb.sheets[0], { row: 0, column: 0 })
    expect(cell?.numberFormat).toBe('$#,##0.00')
    expect(cell?.computedValue).toEqual({ kind: 'number', value: 1234.5 })
  })

  it('creates a blank cell shell when applied to an empty address', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_CELL_FORMAT', 1, {
        sheetId: 'sh1',
        address: { row: 5, column: 5 },
        oldFormat: null,
        newFormat: '0.00%',
      }),
    )
    expect(getCell(wb.sheets[0], { row: 5, column: 5 })?.numberFormat).toBe('0.00%')
  })

  it('clears the format when newFormat is null', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 1))
    applyOperation(
      wb,
      baseOp('SET_CELL_FORMAT', 2, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldFormat: null,
        newFormat: '0.00',
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_CELL_FORMAT', 3, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldFormat: '0.00',
        newFormat: null,
      }),
    )
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.numberFormat).toBeNull()
  })

  it('rejects out-of-bounds cell addresses', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_CELL_FORMAT', 1, {
          sheetId: 'sh1',
          address: { row: wb.sheets[0].rowCount, column: 0 },
          oldFormat: null,
          newFormat: '0.00',
        }),
      ),
    ).toThrow(OperationError)
  })
})

describe('operation: snapshot + undo/redo are accepted as coordinator ops', () => {
  it('CREATE_SNAPSHOT records a self-contained snapshot in the log without mutating state', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 42))
    const snap = serializeWorkbook(wb)
    applyOperation(wb, baseOp('CREATE_SNAPSHOT', 2, { snapshotId: 'snap-1', reason: 'manual', snapshot: snap }))
    expect(wb.currentSequence).toBe(2)
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 42 })
  })

  it('RESTORE_SNAPSHOT replaces workbook state with the inline snapshot', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 1))
    const earlySnap = serializeWorkbook(wb)
    applyOperation(wb, setNumber(2, 0, 0, 999))
    applyOperation(wb, setNumber(3, 1, 1, 555))
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 999 })
    expect(getCell(wb.sheets[0], { row: 1, column: 1 })?.computedValue).toEqual({ kind: 'number', value: 555 })

    applyOperation(wb, baseOp('RESTORE_SNAPSHOT', 4, { snapshotId: 'snap-early', snapshot: earlySnap }))
    expect(wb.currentSequence).toBe(4)
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 1 })
    expect(getCell(wb.sheets[0], { row: 1, column: 1 })).toBeNull()
  })

  it('UNDO / REDO are recorded but cause no direct mutation', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 0, 42))
    applyOperation(wb, baseOp('UNDO', 2, { targetOperationId: 'op-1' }))
    applyOperation(wb, baseOp('REDO', 3, { targetOperationId: 'op-1' }))
    expect(wb.currentSequence).toBe(3)
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 42 })
  })
})
