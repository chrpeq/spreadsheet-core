import { describe, expect, it } from 'vitest'
import { createWorkbook, WorkbookError, type Workbook } from '../src/core/workbook.js'
import { type Operation, type OperationType, OperationError, applyOperation } from '../src/core/operation.js'
import { expectOperationError } from './support/operation-error.js'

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

describe('operation: payload bounds enforcement', () => {
  it('SET_CELL_VALUE rejects negative row', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: -1, column: 0 },
            rawValue: '1',
            formula: null,
            computedValue: { kind: 'number', value: 1 },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it('SET_CELL_VALUE rejects negative column', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: -2 },
            rawValue: '1',
            formula: null,
            computedValue: { kind: 'number', value: 1 },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it('SET_CELL_VALUE rejects non-integer row', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 1.5, column: 0 },
            rawValue: '1',
            formula: null,
            computedValue: { kind: 'number', value: 1 },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it('CLEAR_CELL rejects negative address', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('CLEAR_CELL', 1, {
            sheetId: 'sh1',
            address: { row: -1, column: 0 },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it('SET_CELL_STYLE rejects negative address', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_STYLE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: -1 },
            oldStyleId: null,
            newStyleId: 'x',
          }),
        ),
      WorkbookError,
    )
  })

  it('RESIZE_ROW rejects zero / negative count', () => {
    const wb = newWorkbook()
    expectOperationError(
      () => applyOperation(wb, baseOp('RESIZE_ROW', 1, { sheetId: 'sh1', oldRowCount: 1000, newRowCount: 0 })),
      WorkbookError,
    )
    expectOperationError(
      () => applyOperation(wb, baseOp('RESIZE_ROW', 1, { sheetId: 'sh1', oldRowCount: 1000, newRowCount: -5 })),
      WorkbookError,
    )
  })

  it('RESIZE_COLUMN rejects zero / negative count', () => {
    const wb = newWorkbook()
    expectOperationError(
      () => applyOperation(wb, baseOp('RESIZE_COLUMN', 1, { sheetId: 'sh1', oldColumnCount: 50, newColumnCount: 0 })),
      WorkbookError,
    )
  })

  it('INSERT_ROW rejects negative rowIndex', () => {
    const wb = newWorkbook()
    expectOperationError(
      () => applyOperation(wb, baseOp('INSERT_ROW', 1, { sheetId: 'sh1', rowIndex: -1, rowCount: 1 })),
      WorkbookError,
    )
  })

  it('INSERT_ROW rejects zero rowCount', () => {
    const wb = newWorkbook()
    expectOperationError(
      () => applyOperation(wb, baseOp('INSERT_ROW', 1, { sheetId: 'sh1', rowIndex: 0, rowCount: 0 })),
      WorkbookError,
    )
  })

  it('DELETE_ROW rejects negative rowCount', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(wb, baseOp('DELETE_ROW', 1, { sheetId: 'sh1', rowIndex: 0, rowCount: -3, deletedCells: [] })),
      WorkbookError,
    )
  })

  it('INSERT_COLUMN rejects negative columnIndex', () => {
    const wb = newWorkbook()
    expectOperationError(
      () => applyOperation(wb, baseOp('INSERT_COLUMN', 1, { sheetId: 'sh1', columnIndex: -2, columnCount: 1 })),
      WorkbookError,
    )
  })

  it('DELETE_COLUMN rejects zero columnCount', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('DELETE_COLUMN', 1, { sheetId: 'sh1', columnIndex: 0, columnCount: 0, deletedCells: [] }),
        ),
      WorkbookError,
    )
  })

  it('PASTE_RANGE rejects negative target offsets', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('PASTE_RANGE', 1, {
            sheetId: 'sh1',
            targetRow: -1,
            targetColumn: 0,
            cells: [],
            overwritten: [],
          }),
        ),
      WorkbookError,
    )
  })

  it('PASTE_RANGE rejects negative per-entry offsets', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('PASTE_RANGE', 1, {
            sheetId: 'sh1',
            targetRow: 0,
            targetColumn: 0,
            cells: [
              {
                row: -1,
                column: 0,
                cell: { rawValue: '1', formula: null, computedValue: { kind: 'number', value: 1 }, styleId: null },
              },
            ],
            overwritten: [],
          }),
        ),
      WorkbookError,
    )
  })

  it('CLEAR_RANGE rejects negative bounds', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('CLEAR_RANGE', 1, {
            sheetId: 'sh1',
            startRow: -1,
            endRow: 2,
            startColumn: 0,
            endColumn: 2,
            clearedCells: [],
          }),
        ),
      WorkbookError,
    )
  })

  it('CLEAR_RANGE rejects end < start', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('CLEAR_RANGE', 1, {
          sheetId: 'sh1',
          startRow: 5,
          endRow: 2,
          startColumn: 0,
          endColumn: 2,
          clearedCells: [],
        }),
      ),
    ).toThrow(OperationError)
  })
})

describe('operation: RESTORE_SNAPSHOT mismatched workbook id', () => {
  it('rejects a snapshot whose id does not match the workbook', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('RESTORE_SNAPSHOT', 1, {
          snapshotId: 'snap-wrong',
          snapshot: {
            schema: 'spreadsheet-core.workbook',
            schemaVersion: 2,
            id: 'OTHER_WORKBOOK',
            name: 'Other',
            formatVersion: '0.1.0',
            currentSequence: 0,
            createdAt: NOW,
            updatedAt: NOW,
            sheets: [
              {
                id: 'sh1',
                name: 'Sheet1',
                index: 0,
                rowCount: 1000,
                columnCount: 50,
                cells: [],
              },
            ],
          },
        }),
      ),
    ).toThrow(OperationError)
  })
})
