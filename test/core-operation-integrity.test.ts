/**
 * Guarantees the README states about applyOperation: every stored value is
 * one the engine's own validator accepts, a rejected op changes nothing,
 * recalculatedRefs is complete, every rejection is an OperationError, and
 * host-supplied identifiers cannot silently break recalculation.
 */

import { describe, expect, it } from 'vitest'
import * as publicApi from '../src/index.js'
import {
  applyOperation,
  OperationError,
  replayOperations,
  type Operation,
  type OperationType,
} from '../src/core/operation.js'
import { createWorkbook, getCell, WorkbookError, type CellValue, type Workbook } from '../src/core/workbook.js'
import {
  SerializeError,
  serializeWorkbook,
  validateSnapshot,
  workbookFromJson,
  workbookToJson,
} from '../src/core/serialize.js'
import { captureDeleteState } from '../src/core/capture.js'
import { exportWorkbookToXwbk, importWorkbookFromXwbk } from '../src/format/xwbk.js'
import { expectOperationError } from './support/operation-error.js'

const NOW = '2026-06-12T00:00:00.000Z'

function op(type: OperationType, sequence: number, payload: unknown): Operation {
  return {
    operationId: `op-${sequence}`,
    workbookId: 'wb1',
    sequence,
    baseSequence: null,
    actorId: 'actor-1',
    clientOperationId: `client-${sequence}`,
    operationType: type,
    operationVersion: 1,
    payload,
    createdAt: NOW,
  } as Operation
}

function newWorkbook(initialSheetId = 'sh1'): Workbook {
  return createWorkbook({ id: 'wb1', name: 'T', createdAt: NOW, initialSheetId, initialSheetName: 'Main' })
}

/** SET_CELL_VALUE: `raw` starting with '=' is a formula, anything else a number. */
function setOp(sequence: number, sheetId: string, row: number, column: number, raw: string): Operation {
  const formula = raw.startsWith('=') ? raw : null
  const computedValue: CellValue = formula ? { kind: 'blank' } : { kind: 'number', value: Number(raw) }
  return op('SET_CELL_VALUE', sequence, {
    sheetId,
    address: { row, column },
    rawValue: raw,
    formula,
    computedValue,
    oldRawValue: null,
    oldFormula: null,
    oldComputedValue: { kind: 'blank' },
  })
}

function valueAt(wb: Workbook, sheetIndex: number, row: number, column: number): CellValue | undefined {
  return getCell(wb.sheets[sheetIndex], { row, column })?.computedValue
}

function cell(raw: string | null, value: CellValue) {
  return { rawValue: raw, formula: null, computedValue: value, styleId: null }
}

describe('an overflowing formula stays storable (H-01)', () => {
  it('=2^1024 is #NUM!, and the workbook still validates, round-trips through JSON and .xwbk', async () => {
    const wb = newWorkbook()
    applyOperation(wb, setOp(1, 'sh1', 0, 0, '=2^1024'))
    applyOperation(wb, setOp(2, 'sh1', 0, 1, '=(-8)^(1/3)'))
    applyOperation(wb, setOp(3, 'sh1', 0, 2, '=1E308*10'))
    for (const column of [0, 1, 2]) expect(valueAt(wb, 0, 0, column)).toMatchObject({ kind: 'error', code: '#NUM!' })
    expect(() => validateSnapshot(serializeWorkbook(wb))).not.toThrow()
    expect(valueAt(workbookFromJson(workbookToJson(wb)), 0, 0, 0)).toMatchObject({ kind: 'error', code: '#NUM!' })
    const reopened = await importWorkbookFromXwbk(await exportWorkbookToXwbk(wb, { exportedAt: NOW }))
    expect(valueAt(reopened, 0, 0, 0)).toMatchObject({ kind: 'error', code: '#NUM!' })
  })
})

describe('a rejected op changes nothing (H-02)', () => {
  it('PASTE_RANGE with a bad third entry leaves the sheet and sequence untouched', () => {
    const wb = newWorkbook()
    applyOperation(wb, setOp(1, 'sh1', 5, 5, '1'))
    const before = workbookToJson(wb)
    expectOperationError(
      () =>
        applyOperation(
          wb,
          op('PASTE_RANGE', 2, {
            sheetId: 'sh1',
            targetRow: 0,
            targetColumn: 0,
            cells: [
              { row: 0, column: 0, cell: cell('first', { kind: 'string', value: 'first' }) },
              { row: 1, column: 0, cell: cell('second', { kind: 'string', value: 'second' }) },
              { row: 2, column: 0, cell: cell('bad', { kind: 'number', value: Number.NaN }) },
            ],
            overwritten: [],
          }),
        ),
      WorkbookError,
    )
    expect(workbookToJson(wb)).toBe(before)
    expect(wb.currentSequence).toBe(1)
    expect(valueAt(wb, 0, 0, 0)).toBeUndefined()
  })

  it('PASTE_RANGE with an out-of-bounds last entry writes nothing', () => {
    const wb = newWorkbook()
    const before = workbookToJson(wb)
    expect(() =>
      applyOperation(
        wb,
        op('PASTE_RANGE', 1, {
          sheetId: 'sh1',
          targetRow: 0,
          targetColumn: 0,
          cells: [
            { row: 0, column: 0, cell: cell('a', { kind: 'string', value: 'a' }) },
            { row: 5000, column: 0, cell: cell('b', { kind: 'string', value: 'b' }) },
          ],
          overwritten: [],
        }),
      ),
    ).toThrow(OperationError)
    expect(workbookToJson(wb)).toBe(before)
  })

  it('an undo-of-delete INSERT_ROW with a malformed restore is rejected before the rows shift', () => {
    const wb = newWorkbook()
    applyOperation(wb, setOp(1, 'sh1', 3, 0, '7'))
    const before = workbookToJson(wb)
    expectOperationError(
      () =>
        applyOperation(
          wb,
          op('INSERT_ROW', 2, {
            sheetId: 'sh1',
            rowIndex: 1,
            rowCount: 1,
            restore: {
              deletedCells: [
                { row: 1, column: 0, cell: { ...cell('x', { kind: 'string', value: 'x' }), style: { colour: 'red' } } },
              ],
              refLossFormulas: [],
            },
          }),
        ),
      WorkbookError,
    )
    expect(workbookToJson(wb)).toBe(before)
    expect(valueAt(wb, 0, 3, 0)).toEqual({ kind: 'number', value: 7 })
  })

  it('a replay of the accepted ops reproduces the state after a rejection', () => {
    const wb = newWorkbook()
    const log = [setOp(1, 'sh1', 0, 0, '2'), setOp(2, 'sh1', 0, 1, '=A1*3')]
    for (const entry of log) applyOperation(wb, entry)
    expect(() => applyOperation(wb, setOp(3, 'missing-sheet', 0, 0, '1'))).toThrow(OperationError)
    expect(workbookToJson(replayOperations(newWorkbook(), log))).toBe(workbookToJson(wb))
  })
})

describe('recalculatedRefs is complete (H-03)', () => {
  it('undo of DELETE_COLUMN reports the formula that comes back from #REF!', () => {
    const wb = newWorkbook()
    applyOperation(wb, setOp(1, 'sh1', 0, 2, '5'))
    applyOperation(wb, setOp(2, 'sh1', 0, 5, '=C1*2'))
    const capture = captureDeleteState(serializeWorkbook(wb), 'sh1', 'column', 2, 1)
    const del = op('DELETE_COLUMN', 3, { sheetId: 'sh1', columnIndex: 2, columnCount: 1, ...capture })
    applyOperation(wb, del)
    expect(valueAt(wb, 0, 0, 4)).toMatchObject({ kind: 'error', code: '#REF!' })
    const undo = applyOperation(
      wb,
      op('INSERT_COLUMN', 4, { sheetId: 'sh1', columnIndex: 2, columnCount: 1, restore: capture }),
    )
    expect(valueAt(wb, 0, 0, 5)).toEqual({ kind: 'number', value: 10 })
    expect(undo.recalculatedRefs).toContainEqual({ sheetId: 'sh1', row: 0, column: 5 })
  })
})

describe('host-supplied sheet ids (H-04, M-03)', () => {
  it('a sheet id containing "/" recalculates like any other', () => {
    const wb = newWorkbook('team/s1')
    applyOperation(wb, setOp(1, 'team/s1', 0, 0, '7'))
    const result = applyOperation(wb, setOp(2, 'team/s1', 0, 1, '=A1*2'))
    expect(valueAt(wb, 0, 0, 1)).toEqual({ kind: 'number', value: 14 })
    expect(result.recalculatedRefs).toContainEqual({ sheetId: 'team/s1', row: 0, column: 1 })
    applyOperation(wb, setOp(3, 'team/s1', 0, 0, '8'))
    expect(valueAt(wb, 0, 0, 1)).toEqual({ kind: 'number', value: 16 })
  })

  it('rejects empty workbook and sheet ids at createWorkbook', () => {
    expect(() => createWorkbook({ id: '', name: 'T', createdAt: NOW, initialSheetId: 's' })).toThrow(WorkbookError)
    expect(() => createWorkbook({ id: 'w', name: 'T', createdAt: NOW, initialSheetId: '' })).toThrow(WorkbookError)
    expect(() =>
      createWorkbook({ id: 'w', name: 'T', createdAt: NOW, initialSheetId: 's', initialSheetName: '' }),
    ).toThrow(WorkbookError)
  })

  it.each([
    ['CREATE_SHEET with an empty name', 'CREATE_SHEET', { sheetId: 's2', name: '' }],
    ['CREATE_SHEET with an empty sheetId', 'CREATE_SHEET', { sheetId: '', name: 'Two' }],
    ['CREATE_SHEET with a non-string name', 'CREATE_SHEET', { sheetId: 's2', name: 42 }],
    ['RENAME_SHEET to an empty name', 'RENAME_SHEET', { sheetId: 'sh1', oldName: 'Main', newName: '' }],
    ['RENAME_WORKBOOK to an empty name', 'RENAME_WORKBOOK', { oldName: 'T', newName: '' }],
  ] as const)('rejects %s, so every accepted state still serialises', (_label, type, payload) => {
    const wb = newWorkbook()
    expectOperationError(() => applyOperation(wb, op(type, 1, payload)), WorkbookError)
    expect(() => validateSnapshot(serializeWorkbook(wb))).not.toThrow()
  })
})

describe('every rejection is an OperationError (M-02)', () => {
  it('wraps model and snapshot validator errors, keeping them as cause', () => {
    const wb = newWorkbook()
    const unknownSheet = expectOperationError(() => applyOperation(wb, setOp(1, 'nope', 0, 0, '1')), WorkbookError)
    expect(unknownSheet.message).toContain('Sheet not found: nope')
    const badSnapshot = expectOperationError(
      () => applyOperation(wb, op('CREATE_SNAPSHOT', 1, { snapshotId: 's', reason: 'r', snapshot: { schema: 'x' } })),
      SerializeError,
    )
    expect(badSnapshot.message).toContain('Unknown workbook schema')
  })

  it('gives sequence conflicts their own codes', () => {
    const wb = newWorkbook()
    const codeOf = (fn: () => unknown): string | undefined => {
      try {
        fn()
      } catch (err) {
        return err instanceof OperationError ? err.code : 'not an OperationError'
      }
      return undefined
    }
    expect(codeOf(() => applyOperation(wb, setOp(2, 'sh1', 0, 0, '1')))).toBe('OUT_OF_ORDER')
    expect(codeOf(() => applyOperation(wb, { ...setOp(1, 'sh1', 0, 0, '1'), baseSequence: 5 }))).toBe(
      'STALE_BASE_SEQUENCE',
    )
    expect(codeOf(() => applyOperation(wb, { ...setOp(1, 'sh1', 0, 0, '1'), workbookId: 'other' }))).toBe(
      'WORKBOOK_MISMATCH',
    )
    expect(codeOf(() => applyOperation(wb, op('NO_SUCH_OP' as OperationType, 1, {})))).toBe('INVALID_OPERATION')
  })
})

describe('RENAME_SHEET recalculates (M-05)', () => {
  it('a formula that named the new sheet before it existed resolves in the rename itself', () => {
    const wb = newWorkbook()
    applyOperation(wb, op('CREATE_SHEET', 1, { sheetId: 's2', name: 'Other' }))
    applyOperation(wb, setOp(2, 's2', 0, 0, '21'))
    applyOperation(wb, setOp(3, 'sh1', 0, 0, '=Data!A1*2'))
    expect(valueAt(wb, 0, 0, 0)).toMatchObject({ kind: 'error', code: '#REF!' })
    const rename = applyOperation(wb, op('RENAME_SHEET', 4, { sheetId: 's2', oldName: 'Other', newName: 'Data' }))
    expect(valueAt(wb, 0, 0, 0)).toEqual({ kind: 'number', value: 42 })
    expect(rename.recalculatedRefs).toContainEqual({ sheetId: 'sh1', row: 0, column: 0 })
  })
})

describe('SET_CELL_VALUE validates its whole payload (M-13)', () => {
  const payload = {
    sheetId: 'sh1',
    address: { row: 0, column: 0 },
    rawValue: '1',
    formula: null,
    computedValue: { kind: 'number', value: 1 },
    oldRawValue: null,
    oldFormula: null,
    oldComputedValue: { kind: 'blank' },
  }
  it.each([
    ['rawValue', { rawValue: 1 }],
    ['formula', { formula: { text: '=1' } }],
    ['oldRawValue', { oldRawValue: 7 }],
    ['oldFormula', { oldFormula: false }],
    ['oldComputedValue', { oldComputedValue: { kind: 'number', value: Number.POSITIVE_INFINITY } }],
  ])('rejects a malformed %s', (_field, patch) => {
    const wb = newWorkbook()
    expectOperationError(() => applyOperation(wb, op('SET_CELL_VALUE', 1, { ...payload, ...patch })), WorkbookError)
    expect(wb.sheets[0].cells.size).toBe(0)
  })
})

describe('the core entry point is a curated API (M-10)', () => {
  it('exports the documented functions and none of the model internals', () => {
    for (const name of [
      'applyOperation',
      'invertOperation',
      'replayOperations',
      'createWorkbook',
      'parse',
      'evaluate',
      'OperationError',
    ]) {
      expect(publicApi).toHaveProperty(name)
    }
    for (const internal of [
      'reindexSheets',
      'nextSheetIndex',
      'cellKey',
      'setCellFromPayload',
      'shiftCells',
      'randomId',
      'evalNode',
    ]) {
      expect(publicApi).not.toHaveProperty(internal)
    }
  })
})
