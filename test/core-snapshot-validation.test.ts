import { describe, expect, it } from 'vitest'
import { createWorkbook, type Workbook } from '../src/core/workbook.js'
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

function snapshotWith(overrides: Partial<WorkbookSnapshot>): WorkbookSnapshot {
  const base: WorkbookSnapshot = {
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
        rowCount: 1000,
        columnCount: 50,
        cells: [],
      },
    ],
  }
  return { ...base, ...overrides }
}

describe('snapshot validation: rejected via CREATE_SNAPSHOT', () => {
  it('rejects empty sheets array', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({ sheets: [] })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects negative sheet index', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [{ id: 'sh1', name: 'Sheet1', index: -1, rowCount: 10, columnCount: 5, cells: [] }],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects zero rowCount', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [{ id: 'sh1', name: 'Sheet1', index: 0, rowCount: 0, columnCount: 5, cells: [] }],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects negative columnCount', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [{ id: 'sh1', name: 'Sheet1', index: 0, rowCount: 10, columnCount: -5, cells: [] }],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects duplicate sheet id', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [
        { id: 'sh1', name: 'A', index: 0, rowCount: 10, columnCount: 5, cells: [] },
        { id: 'sh1', name: 'B', index: 1, rowCount: 10, columnCount: 5, cells: [] },
      ],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects duplicate sheet name', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [
        { id: 'sh1', name: 'Same', index: 0, rowCount: 10, columnCount: 5, cells: [] },
        { id: 'sh2', name: 'Same', index: 1, rowCount: 10, columnCount: 5, cells: [] },
      ],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects duplicate sheet index', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [
        { id: 'sh1', name: 'A', index: 0, rowCount: 10, columnCount: 5, cells: [] },
        { id: 'sh2', name: 'B', index: 0, rowCount: 10, columnCount: 5, cells: [] },
      ],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects negative cell row', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [
        {
          id: 'sh1',
          name: 'Sheet1',
          index: 0,
          rowCount: 10,
          columnCount: 5,
          cells: [
            {
              row: -1,
              column: 0,
              rawValue: null,
              formula: null,
              computedValue: { kind: 'blank' },
              displayValue: null,
              valueType: 'blank',
              styleId: null,
              error: null,
              updatedAt: NOW,
            },
          ],
        },
      ],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects duplicate cell coordinates', () => {
    const wb = newWorkbook()
    const cell = {
      row: 0,
      column: 0,
      rawValue: null,
      formula: null,
      computedValue: { kind: 'blank' as const },
      displayValue: null,
      valueType: 'blank' as const,
      styleId: null,
      error: null,
      updatedAt: NOW,
    }
    const snap = snapshotWith({
      sheets: [
        {
          id: 'sh1',
          name: 'Sheet1',
          index: 0,
          rowCount: 10,
          columnCount: 5,
          cells: [cell, cell],
        },
      ],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects empty workbook id', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({ id: '' })
    expectOperationError(
      () => applyOperation(wb, baseOp('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'manual', snapshot: snap })),
      SerializeError,
    )
  })
})

describe('snapshot validation: also enforced through RESTORE_SNAPSHOT', () => {
  it('rejects negative cell row in restore payload', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [
        {
          id: 'sh1',
          name: 'Sheet1',
          index: 0,
          rowCount: 10,
          columnCount: 5,
          cells: [
            {
              row: -1,
              column: 0,
              rawValue: null,
              formula: null,
              computedValue: { kind: 'blank' },
              displayValue: null,
              valueType: 'blank',
              styleId: null,
              error: null,
              updatedAt: NOW,
            },
          ],
        },
      ],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('RESTORE_SNAPSHOT', 1, { snapshotId: 's', snapshot: snap })),
      SerializeError,
    )
  })

  it('rejects zero rowCount in restore payload', () => {
    const wb = newWorkbook()
    const snap = snapshotWith({
      sheets: [{ id: 'sh1', name: 'Sheet1', index: 0, rowCount: 0, columnCount: 5, cells: [] }],
    })
    expectOperationError(
      () => applyOperation(wb, baseOp('RESTORE_SNAPSHOT', 1, { snapshotId: 's', snapshot: snap })),
      SerializeError,
    )
  })
})

describe('CREATE_WORKBOOK apply smoke test', () => {
  it('CREATE_WORKBOOK is accepted as a no-op marker on a pre-created workbook (op log audit trail)', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('CREATE_WORKBOOK', 1, { name: 'Demo', initialSheetId: 'sh1', initialSheetName: 'Sheet1' }),
    )
    expect(wb.currentSequence).toBe(1)
    expect(wb.name).toBe('Demo')
    expect(wb.sheets).toHaveLength(1)
  })
})
