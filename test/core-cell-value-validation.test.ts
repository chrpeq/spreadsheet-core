import { describe, expect, it } from 'vitest'
import { createWorkbook, WorkbookError, type Workbook } from '../src/core/workbook.js'
import { type Operation, type OperationType, applyOperation } from '../src/core/operation.js'
import { SerializeError, type WorkbookSnapshot } from '../src/core/serialize.js'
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

describe('SET_CELL_VALUE rejects malformed computedValue', () => {
  it('rejects unknown kind', () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            rawValue: 'x',
            formula: null,
            computedValue: { kind: 'malarkey', value: 1 },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it("rejects 'number' with a string value", () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            rawValue: '1',
            formula: null,
            computedValue: { kind: 'number', value: '1' },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it("rejects 'number' with NaN / Infinity", () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            rawValue: 'x',
            formula: null,
            computedValue: { kind: 'number', value: Number.NaN },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            rawValue: 'x',
            formula: null,
            computedValue: { kind: 'number', value: Number.POSITIVE_INFINITY },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it("rejects 'string' with non-string value", () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            rawValue: '1',
            formula: null,
            computedValue: { kind: 'string', value: 1 },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it("rejects 'boolean' with non-boolean value", () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            rawValue: 't',
            formula: null,
            computedValue: { kind: 'boolean', value: 'yes' },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it("rejects 'error' with unknown code", () => {
    const wb = newWorkbook()
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_CELL_VALUE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            rawValue: '#WAT',
            formula: null,
            computedValue: { kind: 'error', code: '#WAT' },
            oldRawValue: null,
            oldFormula: null,
            oldComputedValue: { kind: 'blank' },
          }),
        ),
      WorkbookError,
    )
  })

  it("accepts each valid 'error' code", () => {
    const codes = ['#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#N/A', '#NUM!', '#CYCLE!'] as const
    let seq = 0
    const wb = newWorkbook()
    for (const code of codes) {
      seq += 1
      applyOperation(
        wb,
        baseOp('SET_CELL_VALUE', seq, {
          sheetId: 'sh1',
          address: { row: 0, column: seq - 1 },
          rawValue: code,
          formula: null,
          computedValue: { kind: 'error', code },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        }),
      )
    }
    expect(wb.currentSequence).toBe(codes.length)
  })
})

describe('PASTE_RANGE per-entry cell value validation', () => {
  it('rejects an entry whose computedValue has unknown kind', () => {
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
                row: 0,
                column: 0,
                cell: {
                  rawValue: 'x',
                  formula: null,
                  computedValue: { kind: 'malarkey' },
                  styleId: null,
                },
              },
            ],
            overwritten: [],
          }),
        ),
      WorkbookError,
    )
  })
})

function snapshotWithCells(
  cells: Array<{
    row: number
    column: number
    computedValue: unknown
  }>,
  sheetOverrides: Partial<{ rowCount: number; columnCount: number }> = {},
): WorkbookSnapshot {
  return {
    schema: 'spreadsheet-core.workbook',
    schemaVersion: 2,
    id: 'wb1',
    name: 'Demo',
    formatVersion: '0.1.0',
    currentSequence: 0,
    createdAt: NOW,
    updatedAt: NOW,
    sheets: [
      {
        id: 'sh1',
        name: 'Sheet1',
        index: 0,
        rowCount: sheetOverrides.rowCount ?? 1000,
        columnCount: sheetOverrides.columnCount ?? 50,
        cells: cells.map((c) => ({
          row: c.row,
          column: c.column,
          rawValue: null,
          formula: null,
          computedValue: c.computedValue as never,
          displayValue: null,
          valueType: 'blank',
          styleId: null,
          error: null,
          updatedAt: NOW,
        })),
      },
    ],
  }
}

describe('validateSnapshot strict cell-value checks', () => {
  it('CREATE_SNAPSHOT rejects malformed computedValue.kind in a cell', () => {
    const wb = newWorkbook()
    const snap = snapshotWithCells([{ row: 0, column: 0, computedValue: { kind: 'malarkey' } }])
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('CREATE_SNAPSHOT rejects number cell carrying non-finite value', () => {
    const wb = newWorkbook()
    const snap = snapshotWithCells([{ row: 0, column: 0, computedValue: { kind: 'number', value: Number.NaN } }])
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('RESTORE_SNAPSHOT rejects unknown error code in a cell', () => {
    const wb = newWorkbook()
    const snap = snapshotWithCells([{ row: 0, column: 0, computedValue: { kind: 'error', code: '#NOT_REAL' } }])
    expectOperationError(
      () => applyOperation(wb, baseOp('RESTORE_SNAPSHOT', 1, { snapshotId: 's', snapshot: snap })),
      SerializeError,
    )
  })
})

describe('validateSnapshot cell-in-bounds enforcement', () => {
  it('rejects cell row >= sheet.rowCount', () => {
    const wb = newWorkbook()
    const snap = snapshotWithCells([{ row: 10, column: 0, computedValue: { kind: 'number', value: 1 } }], {
      rowCount: 10,
      columnCount: 5,
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects cell column >= sheet.columnCount', () => {
    const wb = newWorkbook()
    const snap = snapshotWithCells([{ row: 0, column: 5, computedValue: { kind: 'number', value: 1 } }], {
      rowCount: 10,
      columnCount: 5,
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('accepts cell at the last valid row/column index', () => {
    const wb = newWorkbook()
    const snap = snapshotWithCells([{ row: 9, column: 4, computedValue: { kind: 'number', value: 1 } }], {
      rowCount: 10,
      columnCount: 5,
    })
    expect(() =>
      applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
    ).not.toThrow()
  })
})
