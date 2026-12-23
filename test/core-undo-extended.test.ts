/**
 * Extended undo coverage: PASTE_RANGE/CLEAR_RANGE
 * inverses, sheet lifecycle (CREATE/DELETE-with-capture/MOVE), structural
 * insert/delete with state capture (incl. #REF!-loss restoration), and
 * cross-reload stack rebuild from the op log.
 */

import { describe, expect, it } from 'vitest'
import { applyOperation, invertOperation, type Operation, type OperationType } from '../src/core/operation.js'
import { createWorkbook, getCell, type Workbook } from '../src/core/workbook.js'
import { serializeWorkbook } from '../src/core/serialize.js'
import { rebuildUndoStacks } from '../src/core/undo-log.js'
import { captureDeleteState, captureSheetState } from '../src/core/capture.js'

const NOW = '2026-06-12T00:00:00.000Z'

let opSeq = 1000
function baseOp(type: OperationType, sequence: number, payload: unknown, actorId = 'actor-1'): Operation {
  opSeq += 1
  return {
    operationId: `op-${opSeq}`,
    workbookId: 'wb1',
    sequence,
    baseSequence: null,
    actorId,
    clientOperationId: `client-${opSeq}`,
    operationType: type,
    operationVersion: 1,
    payload,
    createdAt: NOW,
  } as Operation
}

function newWorkbook(): Workbook {
  return createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1', initialSheetName: 'Sheet1' })
}

function setNumber(wb: Workbook, seq: number, row: number, column: number, value: number): void {
  applyOperation(
    wb,
    baseOp('SET_CELL_VALUE', seq, {
      sheetId: 'sh1',
      address: { row, column },
      rawValue: String(value),
      formula: null,
      computedValue: { kind: 'number', value },
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    }),
  )
}

/** Apply op then its inverse; assert the workbook state round-trips exactly. */
function assertRoundTrip(wb: Workbook, op: Operation): void {
  const stripTimestamps = (s: ReturnType<typeof serializeWorkbook>['sheets'][number]) => ({
    ...s,
    cells: s.cells.map((c) => {
      const copy = { ...c }
      delete (copy as { updatedAt?: string }).updatedAt
      return copy
    }),
  })
  const before = serializeWorkbook(wb)
  applyOperation(wb, { ...op, sequence: wb.currentSequence + 1 })
  const inverse = invertOperation(op)
  expect(inverse).not.toBeNull()
  applyOperation(wb, { ...inverse!, sequence: wb.currentSequence + 1 })
  const after = serializeWorkbook(wb)
  // Sequence/updatedAt advance; structural state must round-trip.
  expect(after.sheets.map(stripTimestamps)).toEqual(before.sheets.map(stripTimestamps))
}

describe('PASTE_RANGE / CLEAR_RANGE inverses', () => {
  it('paste over mixed occupied/empty targets round-trips exactly (blank-clears semantics)', () => {
    const wb = newWorkbook()
    setNumber(wb, 1, 0, 0, 99) // will be overwritten
    const paste = baseOp('PASTE_RANGE', 2, {
      sheetId: 'sh1',
      targetRow: 0,
      targetColumn: 0,
      cells: [
        {
          row: 0,
          column: 0,
          cell: {
            rawValue: '1',
            formula: null,
            computedValue: { kind: 'number', value: 1 },
            styleId: null,
            style: null,
          },
        },
        {
          row: 1,
          column: 0,
          cell: {
            rawValue: '2',
            formula: null,
            computedValue: { kind: 'number', value: 2 },
            styleId: null,
            style: null,
          },
        },
      ],
      overwritten: [
        {
          row: 0,
          column: 0,
          cell: {
            rawValue: '99',
            formula: null,
            computedValue: { kind: 'number', value: 99 },
            styleId: null,
            style: null,
          },
        },
        { row: 1, column: 0, cell: null }, // was empty → undo must CLEAR it
      ],
    })
    assertRoundTrip(wb, paste)
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 99 })
    expect(getCell(wb.sheets[0], { row: 1, column: 0 })).toBeNull() // cleared, not blank record
  })

  it('clear-range inverse restores cleared cells via paste', () => {
    const wb = newWorkbook()
    setNumber(wb, 1, 2, 2, 7)
    setNumber(wb, 2, 3, 3, 8)
    const clear = baseOp('CLEAR_RANGE', 3, {
      sheetId: 'sh1',
      startRow: 2,
      endRow: 3,
      startColumn: 2,
      endColumn: 3,
      clearedCells: [
        {
          row: 2,
          column: 2,
          cell: {
            rawValue: '7',
            formula: null,
            computedValue: { kind: 'number', value: 7 },
            styleId: null,
            style: null,
          },
        },
        {
          row: 3,
          column: 3,
          cell: {
            rawValue: '8',
            formula: null,
            computedValue: { kind: 'number', value: 8 },
            styleId: null,
            style: null,
          },
        },
      ],
    })
    applyOperation(wb, clear)
    expect(getCell(wb.sheets[0], { row: 2, column: 2 })).toBeNull()
    const inverse = invertOperation(clear)!
    applyOperation(wb, { ...inverse, sequence: wb.currentSequence + 1 })
    expect(getCell(wb.sheets[0], { row: 2, column: 2 })?.computedValue).toEqual({ kind: 'number', value: 7 })
    expect(getCell(wb.sheets[0], { row: 3, column: 3 })?.computedValue).toEqual({ kind: 'number', value: 8 })
  })
})

describe('sheet lifecycle inverses', () => {
  it('CREATE_SHEET inverts to DELETE_SHEET', () => {
    const wb = newWorkbook()
    const create = baseOp('CREATE_SHEET', 1, { sheetId: 'sh2', name: 'Extra' })
    applyOperation(wb, create)
    expect(wb.sheets).toHaveLength(2)
    const inverse = invertOperation(create)!
    expect(inverse.operationType).toBe('DELETE_SHEET')
    applyOperation(wb, { ...inverse, sequence: wb.currentSequence + 1 })
    expect(wb.sheets).toHaveLength(1)
  })

  it('DELETE_SHEET with captured content restores cells, sizing, and index', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('CREATE_SHEET', 1, { sheetId: 'sh2', name: 'Data' }))
    applyOperation(
      wb,
      baseOp('SET_CELL_VALUE', 2, {
        sheetId: 'sh2',
        address: { row: 0, column: 0 },
        rawValue: '42',
        formula: null,
        computedValue: { kind: 'number', value: 42 },
        oldRawValue: null,
        oldFormula: null,
        oldComputedValue: { kind: 'blank' },
      }),
    )
    applyOperation(wb, baseOp('SET_COLUMN_WIDTH', 3, { sheetId: 'sh2', columnIndex: 0, oldWidth: null, newWidth: 150 }))
    const snapshot = serializeWorkbook(wb)
    const sheetSnap = snapshot.sheets.find((s) => s.id === 'sh2')!
    const del = baseOp('DELETE_SHEET', 4, { sheetId: 'sh2', deletedSheet: captureSheetState(sheetSnap) })
    applyOperation(wb, del)
    expect(wb.sheets).toHaveLength(1)
    const inverse = invertOperation(del)!
    expect(inverse.operationType).toBe('CREATE_SHEET')
    applyOperation(wb, { ...inverse, sequence: wb.currentSequence + 1 })
    const restored = wb.sheets.find((s) => s.id === 'sh2')!
    expect(restored.name).toBe('Data')
    expect(getCell(restored, { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 42 })
    expect(restored.columnWidths.get(0)).toBe(150)
  })

  it('DELETE_SHEET without captured content (written before capture existed) is not invertible', () => {
    expect(invertOperation(baseOp('DELETE_SHEET', 1, { sheetId: 'sh2' }))).toBeNull()
  })

  it('MOVE_SHEET inverts to the reverse move', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('CREATE_SHEET', 1, { sheetId: 'sh2', name: 'B' }))
    const move = baseOp('MOVE_SHEET', 2, { sheetId: 'sh2', oldIndex: 1, newIndex: 0 })
    assertRoundTrip(wb, move)
  })
})

describe('structural inverses with capture', () => {
  it('DELETE_ROW with capture restores band cells AND #REF!-lost formulas', () => {
    const wb = newWorkbook()
    setNumber(wb, 1, 4, 0, 100) // A5
    applyOperation(
      wb,
      baseOp('SET_CELL_VALUE', 2, {
        sheetId: 'sh1',
        address: { row: 9, column: 0 }, // A10 = A5*2
        rawValue: '=A5*2',
        formula: '=A5*2',
        computedValue: { kind: 'number', value: 200 },
        oldRawValue: null,
        oldFormula: null,
        oldComputedValue: { kind: 'blank' },
      }),
    )
    const snapshot = serializeWorkbook(wb)
    const capture = captureDeleteState(snapshot, 'sh1', 'row', 4, 1)
    expect(capture.deletedCells).toHaveLength(1)
    expect(capture.refLossFormulas).toHaveLength(1)

    const del = baseOp('DELETE_ROW', 3, { sheetId: 'sh1', rowIndex: 4, rowCount: 1, ...capture })
    applyOperation(wb, del)
    // Formula became #REF! and moved up a row.
    expect(getCell(wb.sheets[0], { row: 8, column: 0 })?.formula).toContain('#REF!')

    const inverse = invertOperation(del)!
    expect(inverse.operationType).toBe('INSERT_ROW')
    const undo = applyOperation(wb, { ...inverse, sequence: wb.currentSequence + 1 })
    // Band cell restored, formula text restored, value recalculated.
    expect(getCell(wb.sheets[0], { row: 4, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 100 })
    const formulaCell = getCell(wb.sheets[0], { row: 9, column: 0 })
    expect(formulaCell?.formula).toBe('=A5*2')
    expect(formulaCell?.computedValue).toEqual({ kind: 'number', value: 200 })
    // The restored formula went from #REF! to 200 inside this apply, so the
    // host is told to persist it.
    expect(undo.recalculatedRefs).toContainEqual({ sheetId: 'sh1', row: 9, column: 0 })
  })

  it('DELETE_ROW without a capture marker (written before capture existed) is not invertible', () => {
    expect(
      invertOperation(baseOp('DELETE_ROW', 1, { sheetId: 'sh1', rowIndex: 0, rowCount: 1, deletedCells: [] })),
    ).toBeNull()
  })

  it('INSERT_COLUMN inverts to a lossless delete of the blank band', () => {
    const wb = newWorkbook()
    setNumber(wb, 1, 0, 3, 5)
    const insert = baseOp('INSERT_COLUMN', 2, { sheetId: 'sh1', columnIndex: 1, columnCount: 2 })
    assertRoundTrip(wb, insert)
    expect(getCell(wb.sheets[0], { row: 0, column: 3 })?.computedValue).toEqual({ kind: 'number', value: 5 })
  })
})

describe('rebuildUndoStacks (cross-reload undo)', () => {
  const cellOp = (sequence: number, actorId: string, id: string): Operation =>
    ({
      ...baseOp(
        'SET_CELL_VALUE',
        sequence,
        {
          sheetId: 'sh1',
          address: { row: sequence, column: 0 },
          rawValue: 'x',
          formula: null,
          computedValue: { kind: 'string', value: 'x' },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        },
        actorId,
      ),
      operationId: id,
    }) as Operation

  it('rebuilds own undoable ops, excludes other actors and undo machinery', () => {
    const log: Operation[] = [
      cellOp(1, 'me', 'op-a'),
      cellOp(2, 'someone-else', 'op-other'),
      cellOp(3, 'me', 'op-b'),
      // undo of op-b: inverse machinery at seq 4, marker at seq 5
      cellOp(4, 'me', 'op-b-inverse'),
      { ...baseOp('UNDO', 5, { targetOperationId: 'op-b' }, 'me') },
    ]
    const { undoStack, redoStack } = rebuildUndoStacks(log, 'me')
    expect(undoStack.map((o) => o.operationId)).toEqual(['op-a'])
    expect(redoStack.map((o) => o.operationId)).toEqual(['op-b'])
  })

  it('redo marker moves the op back to the undo stack; a fresh edit clears redo', () => {
    const log: Operation[] = [
      cellOp(1, 'me', 'op-a'),
      cellOp(2, 'me', 'op-a-inverse'),
      { ...baseOp('UNDO', 3, { targetOperationId: 'op-a' }, 'me') },
      cellOp(4, 'me', 'op-a-replay'),
      { ...baseOp('REDO', 5, { targetOperationId: 'op-a' }, 'me') },
      cellOp(6, 'me', 'op-c'),
    ]
    const { undoStack, redoStack } = rebuildUndoStacks(log, 'me')
    expect(undoStack.map((o) => o.operationId)).toEqual(['op-a', 'op-c'])
    expect(redoStack).toEqual([])
  })

  it('non-invertible ops (deletes without captured state) never enter the rebuilt stack', () => {
    const log: Operation[] = [
      cellOp(1, 'me', 'op-a'),
      {
        ...baseOp('DELETE_ROW', 2, { sheetId: 'sh1', rowIndex: 0, rowCount: 1, deletedCells: [] }, 'me'),
        operationId: 'op-legacy',
      },
    ]
    const { undoStack } = rebuildUndoStacks(log, 'me')
    expect(undoStack.map((o) => o.operationId)).toEqual(['op-a'])
  })
})

describe('undo regressions', () => {
  it('rebuild skips derived ops (recalc fan-out inside an undo batch)', () => {
    const primary = {
      ...baseOp(
        'SET_CELL_VALUE',
        1,
        {
          sheetId: 'sh1',
          address: { row: 0, column: 0 },
          rawValue: '1',
          formula: null,
          computedValue: { kind: 'number', value: 1 },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        },
        'me',
      ),
      operationId: 'op-primary',
    } as Operation
    const inverse = {
      ...baseOp(
        'SET_CELL_VALUE',
        2,
        {
          sheetId: 'sh1',
          address: { row: 0, column: 0 },
          rawValue: null,
          formula: null,
          computedValue: { kind: 'blank' },
          oldRawValue: '1',
          oldFormula: null,
          oldComputedValue: { kind: 'number', value: 1 },
          derived: true,
        },
        'me',
      ),
      operationId: 'op-inverse',
    } as Operation
    const fanOut = {
      ...baseOp(
        'SET_CELL_VALUE',
        3,
        {
          sheetId: 'sh1',
          address: { row: 5, column: 0 },
          rawValue: '=A1',
          formula: '=A1',
          computedValue: { kind: 'blank' },
          oldRawValue: '=A1',
          oldFormula: '=A1',
          oldComputedValue: { kind: 'number', value: 1 },
          derived: true,
        },
        'me',
      ),
      operationId: 'op-fanout',
    } as Operation
    // Batch order: [inverse, fanOut, marker] — marker NOT adjacent to inverse.
    const marker = baseOp('UNDO', 4, { targetOperationId: 'op-primary' }, 'me')
    const { undoStack, redoStack } = rebuildUndoStacks([primary, inverse, fanOut, marker], 'me')
    expect(undoStack).toEqual([])
    expect(redoStack.map((o) => o.operationId)).toEqual(['op-primary'])
  })

  it('CLEAR_CELL undo restores rich style and numberFormat (full-fidelity capture)', () => {
    const wb = newWorkbook()
    // Build a styled, formatted cell.
    applyOperation(
      wb,
      baseOp('SET_CELL_VALUE', 1, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        rawValue: '42',
        formula: null,
        computedValue: { kind: 'number', value: 42 },
        oldRawValue: null,
        oldFormula: null,
        oldComputedValue: { kind: 'blank' },
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 2, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: null,
        oldStyle: null,
        newStyle: { bold: true, fillColor: '#112233' },
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_CELL_FORMAT', 3, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldFormat: null,
        newFormat: '0.00',
      }),
    )
    const clear = baseOp('CLEAR_CELL', 4, {
      sheetId: 'sh1',
      address: { row: 0, column: 0 },
      oldRawValue: '42',
      oldFormula: null,
      oldComputedValue: { kind: 'number', value: 42 },
      oldStyleId: null,
      oldStyle: { bold: true, fillColor: '#112233' },
      oldNumberFormat: '0.00',
    })
    applyOperation(wb, clear)
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })).toBeNull()
    const inverse = invertOperation(clear)!
    expect(inverse.operationType).toBe('PASTE_RANGE')
    applyOperation(wb, { ...inverse, sequence: wb.currentSequence + 1 })
    const restored = getCell(wb.sheets[0], { row: 0, column: 0 })
    expect(restored?.computedValue).toEqual({ kind: 'number', value: 42 })
    expect(restored?.style).toEqual({ bold: true, fillColor: '#112233' })
    expect(restored?.numberFormat).toBe('0.00')
  })

  it('PASTE_RANGE undo restores the overwritten cell styling and format', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_CELL_VALUE', 1, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        rawValue: 'old',
        formula: null,
        computedValue: { kind: 'string', value: 'old' },
        oldRawValue: null,
        oldFormula: null,
        oldComputedValue: { kind: 'blank' },
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 2, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: null,
        oldStyle: null,
        newStyle: { italic: true },
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_CELL_FORMAT', 3, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldFormat: null,
        newFormat: '0%',
      }),
    )
    const paste = baseOp('PASTE_RANGE', 4, {
      sheetId: 'sh1',
      targetRow: 0,
      targetColumn: 0,
      cells: [
        {
          row: 0,
          column: 0,
          cell: {
            rawValue: 'new',
            formula: null,
            computedValue: { kind: 'string', value: 'new' },
            styleId: null,
            style: null,
          },
        },
      ],
      overwritten: [
        {
          row: 0,
          column: 0,
          cell: {
            rawValue: 'old',
            formula: null,
            computedValue: { kind: 'string', value: 'old' },
            styleId: null,
            style: { italic: true },
            numberFormat: '0%',
          },
        },
      ],
    })
    applyOperation(wb, paste)
    const inverse = invertOperation(paste)!
    applyOperation(wb, { ...inverse, sequence: wb.currentSequence + 1 })
    const restored = getCell(wb.sheets[0], { row: 0, column: 0 })
    expect(restored?.computedValue).toEqual({ kind: 'string', value: 'old' })
    expect(restored?.style).toEqual({ italic: true })
    expect(restored?.numberFormat).toBe('0%')
  })
})

describe('derived-flag trust model (deliberate, documented)', () => {
  it('a self-marked derived edit only hides itself from the OWN actor’s rebuilt stack', () => {
    const own = {
      ...baseOp(
        'SET_CELL_VALUE',
        1,
        {
          sheetId: 'sh1',
          address: { row: 0, column: 0 },
          rawValue: '1',
          formula: null,
          computedValue: { kind: 'number', value: 1 },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
          derived: true, // maliciously/erroneously self-marked
        },
        'me',
      ),
      operationId: 'op-self-marked',
    } as Operation
    const normal = {
      ...baseOp(
        'SET_CELL_VALUE',
        2,
        {
          sheetId: 'sh1',
          address: { row: 1, column: 0 },
          rawValue: '2',
          formula: null,
          computedValue: { kind: 'number', value: 2 },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        },
        'me',
      ),
      operationId: 'op-normal',
    } as Operation
    const { undoStack: mine } = rebuildUndoStacks([own, normal], 'me')
    // Worst case: the actor loses undo for their own flagged edit. Nothing else.
    expect(mine.map((o) => o.operationId)).toEqual(['op-normal'])
    // Another actor's stacks never contained either op to begin with.
    const { undoStack: theirs, redoStack } = rebuildUndoStacks([own, normal], 'someone-else')
    expect(theirs).toEqual([])
    expect(redoStack).toEqual([])
  })
})
