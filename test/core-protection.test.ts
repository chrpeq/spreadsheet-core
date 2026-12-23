import { describe, expect, it } from 'vitest'
import {
  applyOperation,
  invertOperation,
  OperationError,
  type Operation,
  type OperationType,
} from '../src/core/operation.js'
import {
  assertNamedRanges,
  assertProtectedRanges,
  createWorkbook,
  isCellProtected,
  isValidNamedRangeName,
  resolveNamedRangeSpan,
  WorkbookError,
  type ProtectedRange,
  type Workbook,
} from '../src/core/workbook.js'
import { deserializeWorkbook, serializeWorkbook, workbookToJson } from '../src/core/serialize.js'
import { expectOperationError } from './support/operation-error.js'

const NOW = '2026-06-13T00:00:00.000Z'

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

function lockedRange(id: string, r0: number, r1: number, c0: number, c1: number): ProtectedRange {
  return { id, name: null, kind: 'locked', startRow: r0, endRow: r1, startColumn: c0, endColumn: c1 }
}

function inputRange(id: string, r0: number, r1: number, c0: number, c1: number): ProtectedRange {
  return { id, name: null, kind: 'input', startRow: r0, endRow: r1, startColumn: c0, endColumn: c1 }
}

function setCellValue(
  wb: Workbook,
  seq: number,
  sheetId: string,
  row: number,
  column: number,
  raw: string,
  formula: string | null = null,
): void {
  applyOperation(
    wb,
    baseOp('SET_CELL_VALUE', seq, {
      sheetId,
      address: { row, column },
      rawValue: raw,
      formula,
      computedValue: formula ? { kind: 'blank' } : { kind: 'number', value: Number(raw) },
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    }),
  )
}

describe('protection: isCellProtected semantics', () => {
  it('locked range protects; input range punches an editable hole', () => {
    const sheet = { protectedRanges: [lockedRange('l1', 0, 9, 0, 9), inputRange('i1', 2, 4, 2, 4)] }
    expect(isCellProtected(sheet, 0, 0)).toBe(true)
    expect(isCellProtected(sheet, 3, 3)).toBe(false) // inside input hole
    expect(isCellProtected(sheet, 5, 5)).toBe(true)
    expect(isCellProtected(sheet, 50, 50)).toBe(false) // outside everything
  })

  it('input range alone protects nothing', () => {
    const sheet = { protectedRanges: [inputRange('i1', 0, 5, 0, 5)] }
    expect(isCellProtected(sheet, 2, 2)).toBe(false)
  })
})

describe('protection: assertProtectedRanges validator', () => {
  it('rejects non-arrays, unknown keys, bad kinds, inverted spans, duplicate ids', () => {
    expect(() => assertProtectedRanges('t', 'nope')).toThrow(WorkbookError)
    expect(() => assertProtectedRanges('t', [{ ...lockedRange('a', 0, 1, 0, 1), extra: 1 }])).toThrow(/unknown key/)
    expect(() => assertProtectedRanges('t', [{ ...lockedRange('a', 0, 1, 0, 1), kind: 'frozen' }])).toThrow(/kind/)
    expect(() => assertProtectedRanges('t', [lockedRange('a', 5, 1, 0, 1)])).toThrow(/start must not exceed end/)
    expect(() => assertProtectedRanges('t', [lockedRange('a', 0, 1, 0, 1), inputRange('a', 0, 1, 0, 1)])).toThrow(
      /duplicate id/,
    )
    expect(() => assertProtectedRanges('t', [null])).toThrow(WorkbookError)
  })
})

describe('protection: SET_PROTECTED_RANGES apply + invert', () => {
  it('replaces sheet protection declaratively and inverts by swap', () => {
    const wb = newWorkbook()
    const ranges = [lockedRange('l1', 0, 0, 0, 5)]
    const op = baseOp('SET_PROTECTED_RANGES', 1, { sheetId: 'sh1', oldRanges: [], newRanges: ranges })
    applyOperation(wb, op)
    expect(wb.sheets[0].protectedRanges).toEqual(ranges)

    const inverse = invertOperation(op)
    expect(inverse?.operationType).toBe('SET_PROTECTED_RANGES')
    applyOperation(wb, { ...inverse!, sequence: 2 } as Operation)
    expect(wb.sheets[0].protectedRanges).toEqual([])
  })

  it('rejects ranges exceeding sheet bounds and malformed oldRanges', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_PROTECTED_RANGES', 1, {
          sheetId: 'sh1',
          oldRanges: [],
          newRanges: [lockedRange('l1', 0, 5000, 0, 1)],
        }),
      ),
    ).toThrow(OperationError)
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_PROTECTED_RANGES', 1, { sheetId: 'sh1', oldRanges: [{ bogus: true }], newRanges: [] }),
        ),
      WorkbookError,
    )
  })
})

describe('protection: structural shifts', () => {
  it('insert row above a locked range shifts it down; insert inside expands it', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_PROTECTED_RANGES', 1, { sheetId: 'sh1', oldRanges: [], newRanges: [lockedRange('l1', 5, 8, 0, 3)] }),
    )
    applyOperation(wb, baseOp('INSERT_ROW', 2, { sheetId: 'sh1', rowIndex: 0, rowCount: 2 }))
    expect(wb.sheets[0].protectedRanges[0]).toMatchObject({ startRow: 7, endRow: 10 })
    applyOperation(wb, baseOp('INSERT_ROW', 3, { sheetId: 'sh1', rowIndex: 8, rowCount: 1 }))
    expect(wb.sheets[0].protectedRanges[0]).toMatchObject({ startRow: 7, endRow: 11 })
  })

  it('deleting the whole band drops the protected range; partial delete contracts it', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_PROTECTED_RANGES', 1, {
        sheetId: 'sh1',
        oldRanges: [],
        newRanges: [lockedRange('gone', 2, 3, 0, 1), lockedRange('stays', 10, 14, 0, 1)],
      }),
    )
    applyOperation(wb, baseOp('DELETE_ROW', 2, { sheetId: 'sh1', rowIndex: 2, rowCount: 2 }))
    const ranges = wb.sheets[0].protectedRanges
    expect(ranges).toHaveLength(1)
    expect(ranges[0]).toMatchObject({ id: 'stays', startRow: 8, endRow: 12 })
    applyOperation(wb, baseOp('DELETE_ROW', 3, { sheetId: 'sh1', rowIndex: 9, rowCount: 2 }))
    expect(wb.sheets[0].protectedRanges[0]).toMatchObject({ startRow: 8, endRow: 10 })
  })

  it('column structural ops shift the column axis', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_PROTECTED_RANGES', 1, { sheetId: 'sh1', oldRanges: [], newRanges: [lockedRange('l1', 0, 1, 4, 6)] }),
    )
    applyOperation(wb, baseOp('INSERT_COLUMN', 2, { sheetId: 'sh1', columnIndex: 0, columnCount: 3 }))
    expect(wb.sheets[0].protectedRanges[0]).toMatchObject({ startColumn: 7, endColumn: 9 })
    applyOperation(wb, baseOp('DELETE_COLUMN', 3, { sheetId: 'sh1', columnIndex: 7, columnCount: 3 }))
    expect(wb.sheets[0].protectedRanges).toHaveLength(0)
  })

  it('RESIZE shrink clamps protection into the new bounds and drops fully-out ranges', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_PROTECTED_RANGES', 1, {
        sheetId: 'sh1',
        oldRanges: [],
        newRanges: [lockedRange('clamped', 0, 900, 0, 1), lockedRange('dropped', 950, 980, 0, 1)],
      }),
    )
    applyOperation(wb, baseOp('RESIZE_ROW', 2, { sheetId: 'sh1', oldRowCount: 1000, newRowCount: 500 }))
    const ranges = wb.sheets[0].protectedRanges
    expect(ranges).toHaveLength(1)
    expect(ranges[0]).toMatchObject({ id: 'clamped', endRow: 499 })
  })
})

describe('named ranges: validation + name rules', () => {
  it('isValidNamedRangeName enforces shape and rejects cell-ref lookalikes', () => {
    expect(isValidNamedRangeName('Qty_Range')).toBe(true)
    expect(isValidNamedRangeName('_total.2026')).toBe(true)
    expect(isValidNamedRangeName('A1')).toBe(false)
    expect(isValidNamedRangeName('XFD9999')).toBe(false)
    expect(isValidNamedRangeName('TRUE')).toBe(false)
    expect(isValidNamedRangeName('9lives')).toBe(false)
    expect(isValidNamedRangeName('has space')).toBe(false)
    expect(isValidNamedRangeName('')).toBe(false)
  })

  it('assertNamedRanges rejects duplicates case-insensitively and unknown keys', () => {
    const entry = { name: 'Total', sheetId: 'sh1', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } }
    expect(() => assertNamedRanges('t', [entry, { ...entry, name: 'TOTAL' }])).toThrow(/duplicate name/)
    expect(() => assertNamedRanges('t', [{ ...entry, extra: 1 }])).toThrow(/unknown key/)
    expect(() =>
      assertNamedRanges('t', [{ ...entry, range: { startRow: 2, endRow: 0, startColumn: 0, endColumn: 0 } }]),
    ).toThrow(/start must not exceed end/)
  })
})

describe('named ranges: SET_NAMED_RANGE apply + invert + formula resolution', () => {
  it('creates, resolves in formulas, redefines, and deletes', () => {
    const wb = newWorkbook()
    setCellValue(wb, 1, 'sh1', 0, 0, '10')
    setCellValue(wb, 2, 'sh1', 1, 0, '32')
    applyOperation(
      wb,
      baseOp('SET_NAMED_RANGE', 3, {
        name: 'Total_Span',
        oldEntry: null,
        newEntry: {
          name: 'Total_Span',
          sheetId: 'sh1',
          range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 },
        },
      }),
    )
    setCellValue(wb, 4, 'sh1', 5, 5, '=SUM(Total_Span)', '=SUM(Total_Span)')
    expect(wb.sheets[0].cells.get('5:5')?.computedValue).toEqual({ kind: 'number', value: 42 })

    // Redefine to only the first cell — dependents re-evaluate in the same apply.
    applyOperation(
      wb,
      baseOp('SET_NAMED_RANGE', 5, {
        name: 'Total_Span',
        oldEntry: {
          name: 'Total_Span',
          sheetId: 'sh1',
          range: { startRow: 0, endRow: 1, startColumn: 0, endColumn: 0 },
        },
        newEntry: {
          name: 'Total_Span',
          sheetId: 'sh1',
          range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
        },
      }),
    )
    expect(wb.sheets[0].cells.get('5:5')?.computedValue).toEqual({ kind: 'number', value: 10 })

    // Delete — formula degrades to #NAME?.
    applyOperation(
      wb,
      baseOp('SET_NAMED_RANGE', 6, {
        name: 'Total_Span',
        oldEntry: {
          name: 'Total_Span',
          sheetId: 'sh1',
          range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
        },
        newEntry: null,
      }),
    )
    expect(wb.namedRanges).toHaveLength(0)
    expect(wb.sheets[0].cells.get('5:5')?.computedValue).toMatchObject({ kind: 'error', code: '#NAME?' })
  })

  it('scalar use of a 1x1 name resolves to the cell value; invert swaps entries', () => {
    const wb = newWorkbook()
    setCellValue(wb, 1, 'sh1', 0, 0, '7')
    const createOp = baseOp('SET_NAMED_RANGE', 2, {
      name: 'Seven',
      oldEntry: null,
      newEntry: { name: 'Seven', sheetId: 'sh1', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } },
    })
    applyOperation(wb, createOp)
    setCellValue(wb, 3, 'sh1', 2, 2, '=Seven*2', '=Seven*2')
    expect(wb.sheets[0].cells.get('2:2')?.computedValue).toEqual({ kind: 'number', value: 14 })

    const inverse = invertOperation(createOp)!
    applyOperation(wb, { ...inverse, sequence: 4 } as Operation)
    expect(wb.namedRanges).toHaveLength(0)
  })

  it('rejects invalid names, unknown sheets, out-of-bounds spans, and name mismatches', () => {
    const wb = newWorkbook()
    const entry = (over: object) => ({
      name: 'Good_Name',
      sheetId: 'sh1',
      range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 },
      ...over,
    })
    expectOperationError(
      () =>
        applyOperation(
          wb,
          baseOp('SET_NAMED_RANGE', 1, { name: 'B2', oldEntry: null, newEntry: entry({ name: 'B2' }) }),
        ),
      WorkbookError,
    )
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_NAMED_RANGE', 1, { name: 'Good_Name', oldEntry: null, newEntry: entry({ sheetId: 'nope' }) }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(
        wb,
        baseOp('SET_NAMED_RANGE', 1, {
          name: 'Good_Name',
          oldEntry: null,
          newEntry: entry({ range: { startRow: 0, endRow: 99999, startColumn: 0, endColumn: 0 } }),
        }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(wb, baseOp('SET_NAMED_RANGE', 1, { name: 'Other_Name', oldEntry: null, newEntry: entry({}) })),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(wb, baseOp('SET_NAMED_RANGE', 1, { name: 'Good_Name', oldEntry: null, newEntry: null })),
    ).toThrow(OperationError)
  })
})

describe('named ranges: structural auto-shift + #REF! lifecycle', () => {
  function withNamed(wb: Workbook, seq: number, r0: number, r1: number): void {
    applyOperation(
      wb,
      baseOp('SET_NAMED_RANGE', seq, {
        name: 'Span',
        oldEntry: null,
        newEntry: { name: 'Span', sheetId: 'sh1', range: { startRow: r0, endRow: r1, startColumn: 0, endColumn: 0 } },
      }),
    )
  }

  it('shifts with row inserts and contracts on partial deletes', () => {
    const wb = newWorkbook()
    withNamed(wb, 1, 5, 8)
    applyOperation(wb, baseOp('INSERT_ROW', 2, { sheetId: 'sh1', rowIndex: 0, rowCount: 3 }))
    expect(wb.namedRanges[0].range).toMatchObject({ startRow: 8, endRow: 11 })
    applyOperation(wb, baseOp('DELETE_ROW', 3, { sheetId: 'sh1', rowIndex: 9, rowCount: 1 }))
    expect(wb.namedRanges[0].range).toMatchObject({ startRow: 8, endRow: 10 })
  })

  it('full band delete nulls the range; formulas referencing it yield #REF!; the name survives', () => {
    const wb = newWorkbook()
    setCellValue(wb, 1, 'sh1', 5, 0, '1')
    withNamed(wb, 2, 5, 6)
    setCellValue(wb, 3, 'sh1', 20, 0, '=SUM(Span)', '=SUM(Span)')
    applyOperation(wb, baseOp('DELETE_ROW', 4, { sheetId: 'sh1', rowIndex: 5, rowCount: 2 }))
    expect(wb.namedRanges[0]).toMatchObject({ name: 'Span', range: null })
    expect(wb.sheets[0].cells.get('18:0')?.computedValue).toMatchObject({ kind: 'error', code: '#REF!' })
    expect(resolveNamedRangeSpan(wb, 'Span')).toBeNull()
    expect(resolveNamedRangeSpan(wb, 'Unknown')).toBeUndefined()
  })

  it('DELETE_SHEET nulls names anchored on the sheet; CREATE_SHEET restore re-establishes them', () => {
    const wb = newWorkbook()
    applyOperation(wb, baseOp('CREATE_SHEET', 1, { sheetId: 'sh2', name: 'Data' }))
    applyOperation(
      wb,
      baseOp('SET_NAMED_RANGE', 2, {
        name: 'OnData',
        oldEntry: null,
        newEntry: { name: 'OnData', sheetId: 'sh2', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } },
      }),
    )
    applyOperation(wb, baseOp('DELETE_SHEET', 3, { sheetId: 'sh2' }))
    expect(wb.namedRanges[0]).toMatchObject({ name: 'OnData', range: null })

    applyOperation(
      wb,
      baseOp('CREATE_SHEET', 4, {
        sheetId: 'sh2',
        name: 'Data',
        restore: {
          name: 'Data',
          index: 1,
          rowCount: 1000,
          columnCount: 50,
          cells: [],
          namedRanges: [
            { name: 'OnData', sheetId: 'sh2', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } },
          ],
        },
      }),
    )
    expect(wb.namedRanges[0]).toMatchObject({ name: 'OnData', range: { startRow: 0, endRow: 0 } })
  })
})

describe('protection + named ranges: snapshot round-trip', () => {
  it('serializes both, validates, and round-trips losslessly', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_PROTECTED_RANGES', 1, {
        sheetId: 'sh1',
        oldRanges: [],
        newRanges: [lockedRange('l1', 0, 0, 0, 5), inputRange('i1', 0, 0, 3, 3)],
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_NAMED_RANGE', 2, {
        name: 'Header',
        oldEntry: null,
        newEntry: { name: 'Header', sheetId: 'sh1', range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 5 } },
      }),
    )
    const round = deserializeWorkbook(serializeWorkbook(wb))
    expect(round.sheets[0].protectedRanges).toEqual(wb.sheets[0].protectedRanges)
    expect(round.namedRanges).toEqual(wb.namedRanges)
  })

  it('empty protection/named state is omitted — byte-identical with snapshots written before protection and named ranges existed', () => {
    const wb = newWorkbook()
    const json = workbookToJson(wb)
    expect(json).not.toContain('protectedRanges')
    expect(json).not.toContain('namedRanges')
  })

  it('CREATE_SHEET restore round-trips protection on the restored sheet', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('CREATE_SHEET', 1, {
        sheetId: 'sh2',
        name: 'Locked',
        restore: {
          name: 'Locked',
          index: 1,
          rowCount: 100,
          columnCount: 10,
          cells: [],
          protectedRanges: [lockedRange('l1', 0, 0, 0, 9)],
        },
      }),
    )
    const sheet = wb.sheets.find((s) => s.id === 'sh2')!
    expect(sheet.protectedRanges).toHaveLength(1)
    expect(isCellProtected(sheet, 0, 0)).toBe(true)
  })

  it('rejects restore payloads with out-of-bounds protection or malformed named ranges', () => {
    const wb = newWorkbook()
    expect(() =>
      applyOperation(
        wb,
        baseOp('CREATE_SHEET', 1, {
          sheetId: 'sh2',
          name: 'Bad',
          restore: {
            name: 'Bad',
            index: 1,
            rowCount: 10,
            columnCount: 10,
            cells: [],
            protectedRanges: [lockedRange('l1', 0, 50, 0, 0)],
          },
        }),
      ),
    ).toThrow(OperationError)
    expect(() =>
      applyOperation(
        wb,
        baseOp('CREATE_SHEET', 1, {
          sheetId: 'sh2',
          name: 'Bad',
          restore: {
            name: 'Bad',
            index: 1,
            rowCount: 10,
            columnCount: 10,
            cells: [],
            namedRanges: [{ name: 'A1', sheetId: 'sh2', range: null }],
          },
        }),
      ),
    ).toThrow(OperationError)
  })
})
