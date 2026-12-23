import { describe, expect, it } from 'vitest'
import { createWorkbook, getCell, getSheet, type Workbook } from '../src/core/workbook.js'
import {
  type Operation,
  OperationError,
  applyOperation,
  deduplicateByClientOperationId,
  invertOperation,
  replayOperations,
} from '../src/core/operation.js'

const NOW = '2026-06-06T12:00:00.000Z'
const LATER = '2026-06-06T12:05:00.000Z'

function newWorkbook(): Workbook {
  return createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
}

function setCellOp(seq: number, row: number, col: number, value: number, oldValue: number | null = null): Operation {
  return {
    operationId: `op-${seq}`,
    workbookId: 'wb1',
    sequence: seq,
    baseSequence: seq - 1,
    actorId: 'user-1',
    clientOperationId: `client-${seq}`,
    operationType: 'SET_CELL_VALUE',
    operationVersion: 1,
    payload: {
      sheetId: 'sh1',
      address: { row, column: col },
      rawValue: String(value),
      formula: null,
      computedValue: { kind: 'number', value },
      oldRawValue: oldValue === null ? null : String(oldValue),
      oldFormula: null,
      oldComputedValue: oldValue === null ? { kind: 'blank' } : { kind: 'number', value: oldValue },
    },
    createdAt: LATER,
  }
}

describe('operation: sequence + base-sequence enforcement', () => {
  it('applies a valid in-order operation', () => {
    const wb = newWorkbook()
    applyOperation(wb, setCellOp(1, 0, 0, 42))
    expect(wb.currentSequence).toBe(1)
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 42 })
  })

  it('rejects out-of-order sequence', () => {
    const wb = newWorkbook()
    expect(() => applyOperation(wb, setCellOp(2, 0, 0, 42))).toThrow(OperationError)
  })

  it('rejects stale baseSequence', () => {
    const wb = newWorkbook()
    applyOperation(wb, setCellOp(1, 0, 0, 42))
    const stale = setCellOp(2, 0, 0, 99)
    stale.baseSequence = 0
    expect(() => applyOperation(wb, stale)).toThrow(OperationError)
  })

  it('rejects mismatched workbookId', () => {
    const wb = newWorkbook()
    const op = setCellOp(1, 0, 0, 42)
    ;(op as { workbookId: string }).workbookId = 'other-wb'
    expect(() => applyOperation(wb, op)).toThrow(OperationError)
  })
})

describe('operation: sheet lifecycle', () => {
  it('creates and renames sheets', () => {
    const wb = newWorkbook()
    applyOperation(wb, {
      operationId: 'op-1',
      workbookId: 'wb1',
      sequence: 1,
      baseSequence: 0,
      actorId: 'user-1',
      clientOperationId: 'c1',
      operationType: 'CREATE_SHEET',
      operationVersion: 1,
      payload: { sheetId: 'sh2', name: 'Sheet2' },
      createdAt: LATER,
    })
    expect(wb.sheets).toHaveLength(2)
    expect(getSheet(wb, 'sh2').name).toBe('Sheet2')

    applyOperation(wb, {
      operationId: 'op-2',
      workbookId: 'wb1',
      sequence: 2,
      baseSequence: 1,
      actorId: 'user-1',
      clientOperationId: 'c2',
      operationType: 'RENAME_SHEET',
      operationVersion: 1,
      payload: { sheetId: 'sh2', oldName: 'Sheet2', newName: 'Data' },
      createdAt: LATER,
    })
    expect(getSheet(wb, 'sh2').name).toBe('Data')
  })

  it('refuses to delete the last sheet', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(wb, {
        operationId: 'op-1',
        workbookId: 'wb1',
        sequence: 1,
        baseSequence: 0,
        actorId: 'user-1',
        clientOperationId: 'c1',
        operationType: 'DELETE_SHEET',
        operationVersion: 1,
        payload: { sheetId: 'sh1' },
        createdAt: LATER,
      }),
    ).toThrow(OperationError)
  })

  it('refuses duplicate sheet name', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(wb, {
        operationId: 'op-1',
        workbookId: 'wb1',
        sequence: 1,
        baseSequence: 0,
        actorId: 'user-1',
        clientOperationId: 'c1',
        operationType: 'CREATE_SHEET',
        operationVersion: 1,
        payload: { sheetId: 'sh2', name: 'Sheet1' },
        createdAt: LATER,
      }),
    ).toThrow(OperationError)
  })
})

describe('operation: replay determinism', () => {
  it('two replays from the same op log produce identical cell maps', () => {
    const ops: Operation[] = [
      setCellOp(1, 0, 0, 1),
      setCellOp(2, 0, 1, 2),
      setCellOp(3, 0, 2, 3),
      setCellOp(4, 1, 0, 10, 1),
    ]

    const wbA = newWorkbook()
    const wbB = newWorkbook()
    replayOperations(wbA, ops)
    replayOperations(wbB, [...ops].reverse())

    expect(wbA.currentSequence).toBe(4)
    expect(wbB.currentSequence).toBe(4)

    const cellsA = Array.from(wbA.sheets[0].cells.entries()).sort()
    const cellsB = Array.from(wbB.sheets[0].cells.entries()).sort()
    expect(cellsA).toEqual(cellsB)
  })

  it('replay skips operations at or below current sequence', () => {
    const wb = newWorkbook()
    replayOperations(wb, [setCellOp(1, 0, 0, 7)])
    replayOperations(wb, [setCellOp(1, 0, 0, 999)])
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 7 })
  })
})

describe('operation: invertOperation produces an undo op', () => {
  it('inverts SET_CELL_VALUE to restore the previous value', () => {
    const wb = newWorkbook()
    const forward = setCellOp(1, 0, 0, 100)
    applyOperation(wb, forward)
    const inverse = invertOperation(forward)
    expect(inverse).not.toBeNull()
    if (!inverse) return
    inverse.sequence = 2
    inverse.baseSequence = 1
    applyOperation(wb, inverse)
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'blank' })
  })

  it('returns null for operations that have no undo', () => {
    const op: Operation = {
      operationId: 'op-x',
      workbookId: 'wb1',
      sequence: 1,
      baseSequence: 0,
      actorId: 'user-1',
      clientOperationId: 'c1',
      operationType: 'CREATE_WORKBOOK',
      operationVersion: 1,
      payload: { name: 'Demo', initialSheetId: 'sh1', initialSheetName: 'Sheet1' },
      createdAt: NOW,
    }
    expect(invertOperation(op)).toBeNull()
  })
})

describe('operation: idempotency by clientOperationId', () => {
  it('deduplicates operations carrying the same client id', () => {
    const op = setCellOp(1, 0, 0, 1)
    const dup: Operation = { ...op, operationId: 'op-1b' }
    const result = deduplicateByClientOperationId([op, dup])
    expect(result).toHaveLength(1)
    expect(result[0].operationId).toBe('op-1')
  })

  it('keeps operations with distinct client ids', () => {
    const result = deduplicateByClientOperationId([setCellOp(1, 0, 0, 1), setCellOp(2, 0, 1, 2)])
    expect(result).toHaveLength(2)
  })
})
