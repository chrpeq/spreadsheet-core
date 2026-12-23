import { describe, expect, it } from 'vitest'
import { createWorkbook, type Workbook } from '../src/core/workbook.js'
import { type Operation, type OperationType, OperationError, applyOperation } from '../src/core/operation.js'

const NOW = '2026-06-06T12:00:00.000Z'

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
    createdAt: NOW,
  } as Operation
}

function setNumber(seq: number, row: number, col: number, value: number): Operation {
  return baseOp('SET_CELL_VALUE', seq, {
    sheetId: 'sh1',
    address: { row, column: col },
    rawValue: String(value),
    formula: null,
    computedValue: { kind: 'number', value },
    oldRawValue: null,
    oldFormula: null,
    oldComputedValue: { kind: 'blank' },
  })
}

describe('write ops reject out-of-bounds cell addresses', () => {
  it('SET_CELL_VALUE rejects row >= sheet.rowCount', () => {
    const wb = newWorkbook()
    expect(() => applyOperation(wb, setNumber(1, 1000, 0, 1))).toThrow(OperationError)
  })

  it('SET_CELL_VALUE rejects column >= sheet.columnCount', () => {
    const wb = newWorkbook()
    expect(() => applyOperation(wb, setNumber(1, 0, 50, 1))).toThrow(OperationError)
  })

  it('SET_CELL_VALUE accepts the last valid row/column', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 999, 49, 7))
    expect(wb.currentSequence).toBe(1)
  })

  it('CLEAR_CELL rejects row >= sheet.rowCount', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('CLEAR_CELL', 1, {
          sheetId: 'sh1',
          address: { row: 1000, column: 0 },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        }),
      ),
    ).toThrow(OperationError)
  })

  it('SET_CELL_STYLE rejects column >= sheet.columnCount', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_CELL_STYLE', 1, {
          sheetId: 'sh1',
          address: { row: 0, column: 50 },
          oldStyleId: null,
          newStyleId: 'x',
        }),
      ),
    ).toThrow(OperationError)
  })

  it('PASTE_RANGE rejects an entry that lands out of bounds', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('PASTE_RANGE', 1, {
          sheetId: 'sh1',
          targetRow: 999,
          targetColumn: 49,
          cells: [
            {
              row: 1,
              column: 0,
              cell: {
                rawValue: '1',
                formula: null,
                computedValue: { kind: 'number', value: 1 },
                styleId: null,
              },
            },
          ],
          overwritten: [],
        }),
      ),
    ).toThrow(OperationError)
  })

  it('CLEAR_RANGE rejects an end coord outside the sheet', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('CLEAR_RANGE', 1, {
          sheetId: 'sh1',
          startRow: 0,
          endRow: 1000,
          startColumn: 0,
          endColumn: 0,
          clearedCells: [],
        }),
      ),
    ).toThrow(OperationError)
  })
})

describe('RESIZE_ROW / RESIZE_COLUMN guard against stranding populated cells', () => {
  it('RESIZE_ROW rejects a shrink that would strand existing cells', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 500, 0, 42))
    expect(() =>
      applyOperation(wb, baseOp('RESIZE_ROW', 2, { sheetId: 'sh1', oldRowCount: 1000, newRowCount: 100 })),
    ).toThrow(OperationError)
  })

  it('RESIZE_ROW allows a shrink that does not strand cells', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 10, 0, 42))
    applyOperation(wb, baseOp('RESIZE_ROW', 2, { sheetId: 'sh1', oldRowCount: 1000, newRowCount: 50 }))
    expect(wb.sheets[0].rowCount).toBe(50)
  })

  it('RESIZE_COLUMN rejects a shrink that would strand existing cells', () => {
    const wb = newWorkbook()
    applyOperation(wb, setNumber(1, 0, 40, 42))
    expect(() =>
      applyOperation(wb, baseOp('RESIZE_COLUMN', 2, { sheetId: 'sh1', oldColumnCount: 50, newColumnCount: 10 })),
    ).toThrow(OperationError)
  })

  it('RESIZE_COLUMN allows growth', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('RESIZE_COLUMN', 1, { sheetId: 'sh1', oldColumnCount: 50, newColumnCount: 200 }))
    expect(wb.sheets[0].columnCount).toBe(200)
  })
})

describe('INSERT / DELETE row+column bounds enforcement', () => {
  it('INSERT_ROW rejects rowIndex > current rowCount', () => {
    const wb = newWorkbook()
    expect(() => applyOperation(wb, baseOp('INSERT_ROW', 1, { sheetId: 'sh1', rowIndex: 1001, rowCount: 1 }))).toThrow(
      OperationError,
    )
  })

  it('INSERT_ROW accepts rowIndex equal to current rowCount (append-at-end)', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('INSERT_ROW', 1, { sheetId: 'sh1', rowIndex: 1000, rowCount: 5 }))
    expect(wb.sheets[0].rowCount).toBe(1005)
  })

  it('DELETE_ROW rejects a range that extends past sheet.rowCount', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(wb, baseOp('DELETE_ROW', 1, { sheetId: 'sh1', rowIndex: 998, rowCount: 5, deletedCells: [] })),
    ).toThrow(OperationError)
  })

  it('INSERT_COLUMN rejects columnIndex > current columnCount', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(wb, baseOp('INSERT_COLUMN', 1, { sheetId: 'sh1', columnIndex: 51, columnCount: 1 })),
    ).toThrow(OperationError)
  })

  it('DELETE_COLUMN rejects a range that extends past sheet.columnCount', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('DELETE_COLUMN', 1, {
          sheetId: 'sh1',
          columnIndex: 48,
          columnCount: 5,
          deletedCells: [],
        }),
      ),
    ).toThrow(OperationError)
  })
})
