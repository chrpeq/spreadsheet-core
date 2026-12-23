import { describe, expect, it } from 'vitest'
import { applyOperation, type Operation } from '../src/core/operation.js'
import { createEmptySheetSizing, createWorkbook } from '../src/core/workbook.js'
import {
  SerializeError,
  deserializeWorkbook,
  serializeWorkbook,
  workbookFromJson,
  workbookToJson,
} from '../src/core/serialize.js'

const NOW = '2026-06-06T12:00:00.000Z'
const LATER = '2026-06-06T12:05:00.000Z'

function setCellOp(seq: number, row: number, col: number, value: number): Operation {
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
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    },
    createdAt: LATER,
  }
}

describe('serialize: round-trip', () => {
  it('serializes and deserializes an empty workbook', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    const round = deserializeWorkbook(serializeWorkbook(wb))
    expect(round.id).toBe('wb1')
    expect(round.sheets).toHaveLength(1)
    expect(round.sheets[0].cells.size).toBe(0)
  })

  it('serializes cells in deterministic row-major key order', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    applyOperation(wb, setCellOp(1, 1, 1, 22))
    applyOperation(wb, setCellOp(2, 0, 2, 33))
    applyOperation(wb, setCellOp(3, 0, 0, 11))
    const snapshot = serializeWorkbook(wb)
    expect(snapshot.sheets[0].cells.map((c) => [c.row, c.column])).toEqual([
      [0, 0],
      [0, 2],
      [1, 1],
    ])
  })

  it('JSON round-trips through workbookToJson/workbookFromJson', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    applyOperation(wb, setCellOp(1, 0, 0, 42))
    const json = workbookToJson(wb)
    const restored = workbookFromJson(json)
    expect(restored.id).toBe('wb1')
    expect(restored.currentSequence).toBe(1)
    expect(restored.sheets[0].cells.get('0:0')?.computedValue).toEqual({ kind: 'number', value: 42 })
  })

  it('rejects unknown schema', () => {
    expect(() =>
      deserializeWorkbook({
        schema: 'unknown' as 'spreadsheet-core.workbook',
        schemaVersion: 2,
        id: 'wb1',
        name: 'Demo',
        formatVersion: '0.1.0',
        currentSequence: 0,
        createdAt: NOW,
        updatedAt: NOW,
        sheets: [],
      }),
    ).toThrow(SerializeError)
  })

  it('rejects unsupported schema version', () => {
    expect(() =>
      deserializeWorkbook({
        schema: 'spreadsheet-core.workbook',
        schemaVersion: 99 as 2,
        id: 'wb1',
        name: 'Demo',
        formatVersion: '0.1.0',
        currentSequence: 0,
        createdAt: NOW,
        updatedAt: NOW,
        sheets: [],
      }),
    ).toThrow(SerializeError)
  })

  it('preserves sheet ordering by index on round-trip', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    wb.sheets.push({
      id: 'sh3',
      name: 'C',
      index: 2,
      rowCount: 1000,
      columnCount: 50,
      ...createEmptySheetSizing(),
      cells: new Map(),
      protectedRanges: [],
    })
    wb.sheets.push({
      id: 'sh2',
      name: 'B',
      index: 1,
      rowCount: 1000,
      columnCount: 50,
      ...createEmptySheetSizing(),
      cells: new Map(),
      protectedRanges: [],
    })
    const round = deserializeWorkbook(serializeWorkbook(wb))
    expect(round.sheets.map((s) => s.id)).toEqual(['sh1', 'sh2', 'sh3'])
  })
})
