/**
 * Reference integrity: RENAME_SHEET formula-text rewriting, INSERT/DELETE
 * row/column reference shifting with #REF! on deleted targets and range
 * expand/contract, cross-sheet refs, absolute
 * markers, and dependency consistency after structural ops.
 */

import { describe, expect, it } from 'vitest'
import { rewriteSheetNameInFormula, shiftReferencesInFormula, shiftSpan } from '../src/core/formula/rewrite.js'
import { formatSheetNameForFormula, splitSheetReference } from '../src/core/address.js'
import { applyOperation, type Operation, type OperationType } from '../src/core/operation.js'
import { createWorkbook, getCell, type Workbook } from '../src/core/workbook.js'
import { parse } from '../src/core/formula/parser.js'
import { evaluate } from '../src/core/formula/evaluator.js'
import type { CellValue } from '../src/core/workbook.js'

const NOW = '2026-06-12T00:00:00.000Z'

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

/** SET_CELL_VALUE: `raw` starting with '=' is a formula, anything else a number. */
function setFormula(sequence: number, sheetId: string, row: number, column: number, raw: string): Operation {
  const formula = raw.startsWith('=') ? raw : null
  const computedValue: CellValue = formula ? { kind: 'blank' } : { kind: 'number', value: Number(raw) }
  return baseOp('SET_CELL_VALUE', sequence, {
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

describe('rewriteSheetNameInFormula', () => {
  it.each([
    ['=Sheet2!A1', 'Sheet2', 'Data', '=Data!A1'],
    ['=SUM(Sheet2!A1:Sheet2!B2)', 'Sheet2', 'Data', '=SUM(Data!A1:Data!B2)'],
    ["='Old name'!A1 + 1", 'Old name', 'New', '=New!A1 + 1'],
    ['=Sheet2!$A$1', 'Sheet2', 'My Data', "='My Data'!$A$1"],
    ["='It''s here'!B2", "It's here", 'Plain', '=Plain!B2'],
  ])('%s → rename %s→%s → %s', (input, oldName, newName, expected) => {
    expect(rewriteSheetNameInFormula(input, oldName, newName)).toBe(expected)
  })

  it('returns null when nothing references the renamed sheet (incl. bare refs and strings)', () => {
    expect(rewriteSheetNameInFormula('=A1+B2', 'Sheet2', 'Data')).toBeNull()
    expect(rewriteSheetNameInFormula('=Other!A1', 'Sheet2', 'Data')).toBeNull()
    expect(rewriteSheetNameInFormula('=CONCAT("Sheet2!A1")', 'Sheet2', 'Data')).toBeNull()
  })

  it('matches sheet names case-insensitively (parser semantics)', () => {
    expect(rewriteSheetNameInFormula('=SHEET2!A1', 'Sheet2', 'Data')).toBe('=Data!A1')
  })

  it('formatSheetNameForFormula quotes only when needed', () => {
    expect(formatSheetNameForFormula('Data')).toBe('Data')
    expect(formatSheetNameForFormula('My Data')).toBe("'My Data'")
    expect(formatSheetNameForFormula("It's")).toBe("'It''s'")
  })

  it('quotes names the lexer would not read as a bare sheet name', () => {
    // Digit-first names lex as numbers, TRUE/FALSE as booleans, and
    // cell-shaped names as references.
    expect(formatSheetNameForFormula('2026')).toBe("'2026'")
    expect(formatSheetNameForFormula('1Q')).toBe("'1Q'")
    expect(formatSheetNameForFormula('TRUE')).toBe("'TRUE'")
    expect(formatSheetNameForFormula('false')).toBe("'false'")
    expect(formatSheetNameForFormula('AB12')).toBe("'AB12'")
    expect(formatSheetNameForFormula('_tmp')).toBe('_tmp')
    expect(formatSheetNameForFormula('Q1_2026')).toBe('Q1_2026')
  })

  it('renaming a sheet to a digit-first name keeps referencing formulas valid', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'T', createdAt: NOW, initialSheetId: 's1', initialSheetName: 'Main' })
    applyOperation(wb, baseOp('CREATE_SHEET', 1, { sheetId: 's2', name: 'Other' }))
    applyOperation(wb, setFormula(2, 's2', 0, 0, '7'))
    applyOperation(wb, setFormula(3, 's1', 0, 0, '=Other!A1*2'))
    applyOperation(wb, baseOp('RENAME_SHEET', 4, { sheetId: 's2', oldName: 'Other', newName: '2026' }))
    const cell = getCell(wb.sheets[0], { row: 0, column: 0 })
    expect(cell?.formula).toBe("='2026'!A1*2")
    applyOperation(wb, setFormula(5, 's2', 0, 0, '8'))
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 16 })
  })

  it('splitSheetReference ends a quoted prefix at its closing quote, so a name may contain "!"', () => {
    expect(splitSheetReference("'Q1!Plan'!B2")).toEqual({ prefix: "'Q1!Plan'!", sheetName: 'Q1!Plan', body: 'B2' })
    expect(splitSheetReference("'It''s'!$A$1")).toEqual({ prefix: "'It''s'!", sheetName: "It's", body: '$A$1' })
    expect(splitSheetReference('Data!C3')).toEqual({ prefix: 'Data!', sheetName: 'Data', body: 'C3' })
    expect(splitSheetReference('C3')).toEqual({ prefix: '', sheetName: null, body: 'C3' })
  })
})

describe('shiftSpan', () => {
  it.each([
    // insert: [span] index count → expected
    [0, 2, 'insert', 5, 2, { kind: 'unchanged' }],
    [5, 8, 'insert', 3, 2, { kind: 'shifted', start: 7, end: 10 }],
    [2, 8, 'insert', 5, 2, { kind: 'shifted', start: 2, end: 10 }],
    // delete
    [0, 2, 'delete', 5, 2, { kind: 'unchanged' }],
    [8, 9, 'delete', 3, 2, { kind: 'shifted', start: 6, end: 7 }],
    [4, 5, 'delete', 4, 2, { kind: 'deleted' }],
    [2, 5, 'delete', 4, 3, { kind: 'shifted', start: 2, end: 3 }], // tail clipped
    [5, 9, 'delete', 3, 4, { kind: 'shifted', start: 3, end: 5 }], // head clipped
    [2, 9, 'delete', 4, 3, { kind: 'shifted', start: 2, end: 6 }], // band inside
  ] as const)('span [%i,%i] %s @%i×%i → %o', (start, end, kind, index, count, expected) => {
    expect(shiftSpan(start, end, kind, index, count)).toEqual(expected)
  })
})

describe('shiftReferencesInFormula', () => {
  const spec = (overrides: Partial<Parameters<typeof shiftReferencesInFormula>[1]>) => ({
    targetSheetName: 'Sheet1',
    hostSheetName: 'Sheet1',
    axis: 'row' as const,
    kind: 'insert' as const,
    index: 2,
    count: 1,
    ...overrides,
  })

  it('shifts bare refs at/below an inserted row; leaves refs above untouched', () => {
    expect(shiftReferencesInFormula('=A5+B1', spec({}))).toBe('=A6+B1')
  })

  it('returns null when nothing shifts', () => {
    expect(shiftReferencesInFormula('=A1+B2', spec({ index: 5 }))).toBeNull()
  })

  it('preserves absolute markers ($B2 is above the insert point and stays)', () => {
    expect(shiftReferencesInFormula('=$A$5+$B2', spec({}))).toBe('=$A$6+$B2')
    expect(shiftReferencesInFormula('=$B$3', spec({}))).toBe('=$B$4')
  })

  it('column axis shifts letters', () => {
    expect(shiftReferencesInFormula('=C1+A1', spec({ axis: 'column', index: 1, count: 2 }))).toBe('=E1+A1')
  })

  it('deleted single refs become #REF!', () => {
    expect(shiftReferencesInFormula('=A3+A9', spec({ kind: 'delete', index: 2, count: 1 }))).toBe('=#REF!+A8')
  })

  it('ranges expand on insert inside and contract on delete inside', () => {
    expect(shiftReferencesInFormula('=SUM(A1:A10)', spec({ index: 5, count: 2 }))).toBe('=SUM(A1:A12)')
    expect(shiftReferencesInFormula('=SUM(A1:A10)', spec({ kind: 'delete', index: 4, count: 3 }))).toBe('=SUM(A1:A7)')
  })

  it('range fully inside a deleted band becomes #REF!', () => {
    expect(shiftReferencesInFormula('=SUM(A3:A4)', spec({ kind: 'delete', index: 2, count: 3 }))).toBe('=SUM(#REF!)')
  })

  it('range endpoints clip to the band edges on partial delete', () => {
    expect(shiftReferencesInFormula('=SUM(A3:A10)', spec({ kind: 'delete', index: 0, count: 4 }))).toBe('=SUM(A1:A6)')
  })

  it('cross-sheet refs into the modified sheet shift; bare refs on other sheets do not', () => {
    // Formula lives on Summary; Sheet1 rows were inserted.
    expect(shiftReferencesInFormula('=Sheet1!A5+B5', spec({ hostSheetName: 'Summary' }))).toBe('=Sheet1!A6+B5')
  })

  it('bare refs shift only when the host sheet IS the modified sheet', () => {
    expect(shiftReferencesInFormula('=A5', spec({ hostSheetName: 'Summary' }))).toBeNull()
  })

  it('quoted cross-sheet refs shift and keep their quoting', () => {
    expect(
      shiftReferencesInFormula("='My Data'!A5", spec({ targetSheetName: 'My Data', hostSheetName: 'Summary' })),
    ).toBe("='My Data'!A6")
  })
})

describe('applyOperation integration — formula text follows structural ops', () => {
  function wbWithFormulas(): Workbook {
    const wb = createWorkbook({
      id: 'wb1',
      name: 'WB',
      createdAt: NOW,
      initialSheetId: 'sh1',
      initialSheetName: 'Sheet1',
    })
    let seq = 0
    const set = (
      sheetId: string,
      row: number,
      column: number,
      raw: string,
      formula: string | null,
      value: CellValue,
    ) => {
      applyOperation(
        wb,
        baseOp('SET_CELL_VALUE', ++seq, {
          sheetId,
          address: { row, column },
          rawValue: raw,
          formula,
          computedValue: value,
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        }),
      )
    }
    applyOperation(wb, baseOp('CREATE_SHEET', ++seq, { sheetId: 'sh2', name: 'Summary' }))
    set('sh1', 4, 0, '100', null, { kind: 'number', value: 100 })
    set('sh1', 5, 0, '=A5*2', '=A5*2', { kind: 'number', value: 200 })
    set('sh2', 0, 0, '=Sheet1!A5+1', '=Sheet1!A5+1', { kind: 'number', value: 101 })
    // Reset seq bookkeeping: applyOperation enforces sequence continuity.
    return wb
  }

  it('RENAME_SHEET rewrites cross-sheet formulas (and rawValue) everywhere', () => {
    const wb = wbWithFormulas()
    applyOperation(
      wb,
      baseOp('RENAME_SHEET', wb.currentSequence + 1, { sheetId: 'sh1', oldName: 'Sheet1', newName: 'Price Data' }),
    )
    const cell = getCell(wb.sheets[1], { row: 0, column: 0 })
    expect(cell?.formula).toBe("='Price Data'!A5+1")
    expect(cell?.rawValue).toBe("='Price Data'!A5+1")
    // Same-sheet bare refs untouched by a rename.
    expect(getCell(wb.sheets[0], { row: 5, column: 0 })?.formula).toBe('=A5*2')
  })

  it('INSERT_ROW shifts same-sheet and cross-sheet formulas with the data', () => {
    const wb = wbWithFormulas()
    applyOperation(wb, baseOp('INSERT_ROW', wb.currentSequence + 1, { sheetId: 'sh1', rowIndex: 0, rowCount: 2 }))
    // The formula cell itself moved from row 5 to row 7; its ref follows the data (A5 → A7).
    expect(getCell(wb.sheets[0], { row: 7, column: 0 })?.formula).toBe('=A7*2')
    expect(getCell(wb.sheets[1], { row: 0, column: 0 })?.formula).toBe('=Sheet1!A7+1')
  })

  it('DELETE_ROW turns dangling refs into #REF! and re-evaluation propagates the error', () => {
    const wb = wbWithFormulas()
    applyOperation(
      wb,
      baseOp('DELETE_ROW', wb.currentSequence + 1, { sheetId: 'sh1', rowIndex: 4, rowCount: 1, deletedCells: [] }),
    )
    const summary = getCell(wb.sheets[1], { row: 0, column: 0 })
    // Deviation from Excel's `Sheet1!#REF!` display form: the engine's lexer
    // treats `#REF!` as a literal error token, so the prefix is dropped —
    // evaluation is identical.
    expect(summary?.formula).toBe('=#REF!+1')
    // The rewritten text evaluates to a #REF! error — dependency-consistent.
    const result = evaluate(parse(summary!.formula!), {
      getCellValue: () => ({ kind: 'blank' }),
    })
    expect(result).toMatchObject({ kind: 'error', code: '#REF!' })
    // Computed/display values must be recalculated inside
    // apply, never left stale next to rewritten text.
    expect(summary?.computedValue).toMatchObject({ kind: 'error', code: '#REF!' })
    expect(summary?.displayValue).toBe('#REF!')
    expect(summary?.error).toBe('#REF!')
  })

  it('INSERT_ROW recalculates shifted formulas (values stay correct, never stale)', () => {
    const wb = wbWithFormulas()
    applyOperation(wb, baseOp('INSERT_ROW', wb.currentSequence + 1, { sheetId: 'sh1', rowIndex: 0, rowCount: 2 }))
    // =A7*2 still points at the moved 100 → still 200; =Sheet1!A7+1 → 101.
    expect(getCell(wb.sheets[0], { row: 7, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 200 })
    expect(getCell(wb.sheets[1], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 101 })
  })

  it('DELETE_ROW recalculates contracted SUM ranges to the new total', () => {
    const wb = createWorkbook({
      id: 'wb1',
      name: 'WB',
      createdAt: NOW,
      initialSheetId: 'sh1',
      initialSheetName: 'Sheet1',
    })
    let seq = 0
    const setNum = (row: number, value: number) =>
      applyOperation(
        wb,
        baseOp('SET_CELL_VALUE', ++seq, {
          sheetId: 'sh1',
          address: { row, column: 0 },
          rawValue: String(value),
          formula: null,
          computedValue: { kind: 'number', value },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        }),
      )
    setNum(0, 10)
    setNum(1, 20)
    setNum(2, 30)
    applyOperation(
      wb,
      baseOp('SET_CELL_VALUE', ++seq, {
        sheetId: 'sh1',
        address: { row: 5, column: 0 },
        rawValue: '=SUM(A1:A3)',
        formula: '=SUM(A1:A3)',
        computedValue: { kind: 'number', value: 60 },
        oldRawValue: null,
        oldFormula: null,
        oldComputedValue: { kind: 'blank' },
      }),
    )
    applyOperation(wb, baseOp('DELETE_ROW', ++seq, { sheetId: 'sh1', rowIndex: 1, rowCount: 1, deletedCells: [] }))
    const cell = getCell(wb.sheets[0], { row: 4, column: 0 })
    expect(cell?.formula).toBe('=SUM(A1:A2)')
    expect(cell?.computedValue).toEqual({ kind: 'number', value: 40 })
    expect(cell?.displayValue).toBe('40')
  })
})
