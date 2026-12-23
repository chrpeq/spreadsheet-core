import { describe, expect, it } from 'vitest'
import {
  applyOperation,
  invertOperation,
  replayOperations,
  OperationError,
  type Operation,
  type OperationType,
} from '../src/core/operation.js'
import {
  createWorkbook,
  MAX_COLUMN_WIDTH_PX,
  MIN_COLUMN_WIDTH_PX,
  MIN_ROW_HEIGHT_PX,
  type Workbook,
} from '../src/core/workbook.js'
import { deserializeWorkbook, serializeWorkbook, validateSnapshot, SerializeError } from '../src/core/serialize.js'

const NOW = '2026-06-12T00:00:00.000Z'

function newWorkbook(): Workbook {
  return createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
}

function baseOp(type: OperationType, sequence: number, payload: unknown): Operation {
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

describe('sizing ops: SET_COLUMN_WIDTH / SET_ROW_HEIGHT', () => {
  it('sets, replaces, and resets a column width', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 3, oldWidth: null, newWidth: 140 }))
    expect(wb.sheets[0].columnWidths.get(3)).toBe(140)
    applyOperation(wb, baseOp('SET_COLUMN_WIDTH', 2, { sheetId: 'sh1', columnIndex: 3, oldWidth: 140, newWidth: 220 }))
    expect(wb.sheets[0].columnWidths.get(3)).toBe(220)
    applyOperation(wb, baseOp('SET_COLUMN_WIDTH', 3, { sheetId: 'sh1', columnIndex: 3, oldWidth: 220, newWidth: null }))
    expect(wb.sheets[0].columnWidths.has(3)).toBe(false)
  })

  it('sets and resets a row height', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('SET_ROW_HEIGHT', 1, { sheetId: 'sh1', rowIndex: 7, oldHeight: null, newHeight: 48 }))
    expect(wb.sheets[0].rowHeights.get(7)).toBe(48)
    applyOperation(wb, baseOp('SET_ROW_HEIGHT', 2, { sheetId: 'sh1', rowIndex: 7, oldHeight: 48, newHeight: null }))
    expect(wb.sheets[0].rowHeights.has(7)).toBe(false)
  })

  it('rejects widths outside the px clamp and non-integer values', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_COLUMN_WIDTH', 1, {
          sheetId: 'sh1',
          columnIndex: 0,
          oldWidth: null,
          newWidth: MIN_COLUMN_WIDTH_PX - 1,
        }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_COLUMN_WIDTH', 1, {
          sheetId: 'sh1',
          columnIndex: 0,
          oldWidth: null,
          newWidth: MAX_COLUMN_WIDTH_PX + 1,
        }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 0, oldWidth: null, newWidth: 100.5 }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_ROW_HEIGHT', 1, { sheetId: 'sh1', rowIndex: 0, oldHeight: null, newHeight: MIN_ROW_HEIGHT_PX - 1 }),
      ),
    ).toThrow(OperationError)
  })

  it('rejects out-of-bounds indices', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 50, oldWidth: null, newWidth: 100 }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_ROW_HEIGHT', 1, { sheetId: 'sh1', rowIndex: 1000, oldHeight: null, newHeight: 30 }),
      ),
    ).toThrow(OperationError)
  })

  it('inverts width/height ops by swapping old/new', () => {
    const wb = newWorkbook()
    const op = baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 2, oldWidth: null, newWidth: 180 })
    applyOperation(wb, op)
    const inverse = invertOperation(op)
    expect(inverse).not.toBeNull()
    applyOperation(wb, { ...inverse!, sequence: 2 })
    expect(wb.sheets[0].columnWidths.has(2)).toBe(false)
  })
})

describe('sizing ops: SET_ROW_HIDDEN / SET_COLUMN_HIDDEN', () => {
  it('hides and unhides ranges via entries', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_ROW_HIDDEN', 1, {
        sheetId: 'sh1',
        entries: [
          { index: 4, hidden: true },
          { index: 5, hidden: true },
        ],
        oldEntries: [
          { index: 4, hidden: false },
          { index: 5, hidden: false },
        ],
      }),
    )
    expect(wb.sheets[0].hiddenRows.has(4)).toBe(true)
    expect(wb.sheets[0].hiddenRows.has(5)).toBe(true)
    applyOperation(
      wb,
      baseOp('SET_ROW_HIDDEN', 2, {
        sheetId: 'sh1',
        entries: [{ index: 4, hidden: false }],
        oldEntries: [{ index: 4, hidden: true }],
      }),
    )
    expect(wb.sheets[0].hiddenRows.has(4)).toBe(false)
    expect(wb.sheets[0].hiddenRows.has(5)).toBe(true)
  })

  it('hide/unhide preserves custom widths across the cycle', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 1, oldWidth: null, newWidth: 200 }))
    applyOperation(
      wb,
      baseOp('SET_COLUMN_HIDDEN', 2, {
        sheetId: 'sh1',
        entries: [{ index: 1, hidden: true }],
        oldEntries: [{ index: 1, hidden: false }],
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_COLUMN_HIDDEN', 3, {
        sheetId: 'sh1',
        entries: [{ index: 1, hidden: false }],
        oldEntries: [{ index: 1, hidden: true }],
      }),
    )
    expect(wb.sheets[0].columnWidths.get(1)).toBe(200)
  })

  it('refuses to hide every row', () => {
    const wb = newWorkbook()
    const allRows = Array.from({ length: 1000 }, (_, i) => ({ index: i, hidden: true }))
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_ROW_HIDDEN', 1, {
          sheetId: 'sh1',
          entries: allRows,
          oldEntries: allRows.map((e) => ({ index: e.index, hidden: false })),
        }),
      ),
    ).toThrow(OperationError)
  })

  it('rejects duplicate and out-of-bounds entries', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_COLUMN_HIDDEN', 1, {
          sheetId: 'sh1',
          entries: [
            { index: 1, hidden: true },
            { index: 1, hidden: false },
          ],
          oldEntries: [],
        }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_COLUMN_HIDDEN', 1, {
          sheetId: 'sh1',
          entries: [{ index: 50, hidden: true }],
          oldEntries: [],
        }),
      ),
    ).toThrow(OperationError)
  })

  it('inverts hidden ops by swapping entries/oldEntries', () => {
    const wb = newWorkbook()
    const op = baseOp('SET_ROW_HIDDEN', 1, {
      sheetId: 'sh1',
      entries: [{ index: 9, hidden: true }],
      oldEntries: [{ index: 9, hidden: false }],
    })
    applyOperation(wb, op)
    expect(wb.sheets[0].hiddenRows.has(9)).toBe(true)
    const inverse = invertOperation(op)
    applyOperation(wb, { ...inverse!, sequence: 2 })
    expect(wb.sheets[0].hiddenRows.has(9)).toBe(false)
  })
})

describe('sizing ops: SET_FROZEN', () => {
  it('sets and clears frozen panes', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_FROZEN', 1, {
        sheetId: 'sh1',
        oldFrozenRows: 0,
        oldFrozenColumns: 0,
        newFrozenRows: 2,
        newFrozenColumns: 1,
      }),
    )
    expect(wb.sheets[0].frozenRows).toBe(2)
    expect(wb.sheets[0].frozenColumns).toBe(1)
    const inverse = invertOperation(
      baseOp('SET_FROZEN', 1, {
        sheetId: 'sh1',
        oldFrozenRows: 0,
        oldFrozenColumns: 0,
        newFrozenRows: 2,
        newFrozenColumns: 1,
      }),
    )
    applyOperation(wb, { ...inverse!, sequence: 2 })
    expect(wb.sheets[0].frozenRows).toBe(0)
    expect(wb.sheets[0].frozenColumns).toBe(0)
  })

  it('rejects freezing the whole sheet', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_FROZEN', 1, {
          sheetId: 'sh1',
          oldFrozenRows: 0,
          oldFrozenColumns: 0,
          newFrozenRows: 1000,
          newFrozenColumns: 0,
        }),
      ),
    ).toThrow(OperationError)
  })
})

describe('sizing state under structural ops', () => {
  it('INSERT_ROW shifts row heights, hidden rows, and grows frozen region', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('SET_ROW_HEIGHT', 1, { sheetId: 'sh1', rowIndex: 5, oldHeight: null, newHeight: 40 }))
    applyOperation(
      wb,
      baseOp('SET_ROW_HIDDEN', 2, {
        sheetId: 'sh1',
        entries: [{ index: 8, hidden: true }],
        oldEntries: [{ index: 8, hidden: false }],
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_FROZEN', 3, {
        sheetId: 'sh1',
        oldFrozenRows: 0,
        oldFrozenColumns: 0,
        newFrozenRows: 3,
        newFrozenColumns: 0,
      }),
    )
    applyOperation(wb, baseOp('INSERT_ROW', 4, { sheetId: 'sh1', rowIndex: 2, rowCount: 2 }))
    const sheet = wb.sheets[0]
    expect(sheet.rowHeights.get(7)).toBe(40)
    expect(sheet.rowHeights.has(5)).toBe(false)
    expect(sheet.hiddenRows.has(10)).toBe(true)
    expect(sheet.hiddenRows.has(8)).toBe(false)
    expect(sheet.frozenRows).toBe(5) // insert inside frozen region grows it
  })

  it('DELETE_COLUMN drops deleted sizing entries and shifts the rest', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 2, oldWidth: null, newWidth: 150 }))
    applyOperation(wb, baseOp('SET_COLUMN_WIDTH', 2, { sheetId: 'sh1', columnIndex: 5, oldWidth: null, newWidth: 175 }))
    applyOperation(
      wb,
      baseOp('SET_COLUMN_HIDDEN', 3, {
        sheetId: 'sh1',
        entries: [{ index: 5, hidden: true }],
        oldEntries: [{ index: 5, hidden: false }],
      }),
    )
    applyOperation(wb, baseOp('DELETE_COLUMN', 4, { sheetId: 'sh1', columnIndex: 2, columnCount: 1, deletedCells: [] }))
    const sheet = wb.sheets[0]
    expect(sheet.columnWidths.has(2)).toBe(false)
    expect(sheet.columnWidths.get(4)).toBe(175)
    expect(sheet.hiddenColumns.has(4)).toBe(true)
  })

  it('DELETE_ROW inside the frozen region shrinks it', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_FROZEN', 1, {
        sheetId: 'sh1',
        oldFrozenRows: 0,
        oldFrozenColumns: 0,
        newFrozenRows: 4,
        newFrozenColumns: 0,
      }),
    )
    applyOperation(wb, baseOp('DELETE_ROW', 2, { sheetId: 'sh1', rowIndex: 1, rowCount: 2, deletedCells: [] }))
    expect(wb.sheets[0].frozenRows).toBe(2)
  })

  it('RESIZE_COLUMN shrink prunes out-of-bounds entries and clamps frozen', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 40, oldWidth: null, newWidth: 120 }),
    )
    applyOperation(
      wb,
      baseOp('SET_COLUMN_HIDDEN', 2, {
        sheetId: 'sh1',
        entries: [{ index: 45, hidden: true }],
        oldEntries: [{ index: 45, hidden: false }],
      }),
    )
    applyOperation(wb, baseOp('RESIZE_COLUMN', 3, { sheetId: 'sh1', oldColumnCount: 50, newColumnCount: 10 }))
    const sheet = wb.sheets[0]
    expect(sheet.columnWidths.has(40)).toBe(false)
    expect(sheet.hiddenColumns.has(45)).toBe(false)
    expect(sheet.columnCount).toBe(10)
  })
})

describe('sizing snapshot round-trip', () => {
  function sizedWorkbook(): Workbook {
    const wb = newWorkbook()
    let seq = 0
    applyOperation(
      wb,
      baseOp('SET_COLUMN_WIDTH', ++seq, { sheetId: 'sh1', columnIndex: 0, oldWidth: null, newWidth: 140 }),
    )
    applyOperation(wb, baseOp('SET_ROW_HEIGHT', ++seq, { sheetId: 'sh1', rowIndex: 3, oldHeight: null, newHeight: 36 }))
    applyOperation(
      wb,
      baseOp('SET_ROW_HIDDEN', ++seq, {
        sheetId: 'sh1',
        entries: [{ index: 6, hidden: true }],
        oldEntries: [{ index: 6, hidden: false }],
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_COLUMN_HIDDEN', ++seq, {
        sheetId: 'sh1',
        entries: [{ index: 7, hidden: true }],
        oldEntries: [{ index: 7, hidden: false }],
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_FROZEN', ++seq, {
        sheetId: 'sh1',
        oldFrozenRows: 0,
        oldFrozenColumns: 0,
        newFrozenRows: 1,
        newFrozenColumns: 2,
      }),
    )
    return wb
  }

  it('serialize → deserialize preserves all sizing state', () => {
    const wb = sizedWorkbook()
    const round = deserializeWorkbook(serializeWorkbook(wb))
    const sheet = round.sheets[0]
    expect(sheet.columnWidths.get(0)).toBe(140)
    expect(sheet.rowHeights.get(3)).toBe(36)
    expect(sheet.hiddenRows.has(6)).toBe(true)
    expect(sheet.hiddenColumns.has(7)).toBe(true)
    expect(sheet.frozenRows).toBe(1)
    expect(sheet.frozenColumns).toBe(2)
  })

  it('default sizing serializes with no sizing keys (byte-identical with snapshots written before sizing existed)', () => {
    const snapshot = serializeWorkbook(newWorkbook())
    const sheet = snapshot.sheets[0]
    expect(sheet.columnWidths).toBeUndefined()
    expect(sheet.rowHeights).toBeUndefined()
    expect(sheet.hiddenRows).toBeUndefined()
    expect(sheet.hiddenColumns).toBeUndefined()
    expect(sheet.frozenRows).toBeUndefined()
    expect(sheet.frozenColumns).toBeUndefined()
  })

  it('validator rejects out-of-range, duplicate, and all-hidden sizing payloads', () => {
    const base = serializeWorkbook(newWorkbook())
    const withBadWidth = {
      ...base,
      sheets: [{ ...base.sheets[0], columnWidths: [{ index: 50, width: 100 }] }],
    }
    expect(() => validateSnapshot(withBadWidth)).toThrow(SerializeError)
    const withDup = {
      ...base,
      sheets: [
        {
          ...base.sheets[0],
          rowHeights: [
            { index: 1, height: 30 },
            { index: 1, height: 40 },
          ],
        },
      ],
    }
    expect(() => validateSnapshot(withDup)).toThrow(SerializeError)
    const allHidden = {
      ...base,
      sheets: [{ ...base.sheets[0], hiddenColumns: Array.from({ length: 50 }, (_, i) => i) }],
    }
    expect(() => validateSnapshot(allHidden)).toThrow(SerializeError)
    const badFrozen = {
      ...base,
      sheets: [{ ...base.sheets[0], frozenRows: 1000 }],
    }
    expect(() => validateSnapshot(badFrozen)).toThrow(SerializeError)
  })

  it('replay reproduces sizing state deterministically', () => {
    const ops: Operation[] = [
      baseOp('SET_COLUMN_WIDTH', 1, { sheetId: 'sh1', columnIndex: 0, oldWidth: null, newWidth: 140 }),
      baseOp('SET_ROW_HIDDEN', 2, {
        sheetId: 'sh1',
        entries: [{ index: 2, hidden: true }],
        oldEntries: [{ index: 2, hidden: false }],
      }),
      baseOp('SET_FROZEN', 3, {
        sheetId: 'sh1',
        oldFrozenRows: 0,
        oldFrozenColumns: 0,
        newFrozenRows: 1,
        newFrozenColumns: 0,
      }),
      baseOp('INSERT_ROW', 4, { sheetId: 'sh1', rowIndex: 0, rowCount: 1 }),
    ]
    const a = replayOperations(newWorkbook(), ops)
    const b = replayOperations(newWorkbook(), ops)
    expect(serializeWorkbook(a)).toEqual(serializeWorkbook(b))
    expect(a.sheets[0].hiddenRows.has(3)).toBe(true)
    expect(a.sheets[0].frozenRows).toBe(2)
  })
})
