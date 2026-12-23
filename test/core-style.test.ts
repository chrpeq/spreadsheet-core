/**
 * Rich style payload tests: SET_CELL_STYLE apply/invert with style payloads,
 * compatibility with styleId-only ops, snapshot round-trip, validator
 * rejections, and `.xlsx` style + typed-date round-trips.
 */

import { describe, expect, it } from 'vitest'
import { applyOperation, invertOperation, type Operation, type OperationType } from '../src/core/operation.js'
import { createWorkbook, getCell, setCell, type CellStyle, type Workbook } from '../src/core/workbook.js'
import { deserializeWorkbook, serializeWorkbook, validateSnapshot, SerializeError } from '../src/core/serialize.js'
import { workbookToXlsx, xlsxToWorkbook } from '../src/format/xlsx.js'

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

const RICH: CellStyle = {
  bold: true,
  italic: true,
  fontSize: 16,
  textColor: '#ff0000',
  fillColor: '#222244',
  align: 'center',
}

describe('SET_CELL_STYLE rich payload', () => {
  it('applies and clears a rich style', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 1, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: null,
        oldStyle: null,
        newStyle: RICH,
      }),
    )
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.style).toEqual(RICH)
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 2, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: null,
        oldStyle: RICH,
        newStyle: null,
      }),
    )
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.style).toBeNull()
  })

  it('legacy ops (no style fields) leave the rich style untouched', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 1, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: null,
        oldStyle: null,
        newStyle: RICH,
      }),
    )
    // Older op shape: styleId only, no style keys.
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 2, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: 'legacy-style-1',
      }),
    )
    const cell = getCell(wb.sheets[0], { row: 0, column: 0 })
    expect(cell?.styleId).toBe('legacy-style-1')
    expect(cell?.style).toEqual(RICH)
  })

  it('inverts by swapping old/new styles', () => {
    const op = baseOp('SET_CELL_STYLE', 1, {
      sheetId: 'sh1',
      address: { row: 0, column: 0 },
      oldStyleId: null,
      newStyleId: null,
      oldStyle: null,
      newStyle: RICH,
    })
    const wb = newWorkbook()
    applyOperation(wb, op)
    const inverse = invertOperation(op)!
    applyOperation(wb, { ...inverse, sequence: 2 })
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.style).toBeNull()
  })

  it('rejects invalid style payloads', () => {
    const wb = newWorkbook()
    for (const bad of [
      { bold: 'yes' },
      { fontSize: 200 },
      { fontSize: 10.5 },
      { textColor: 'red' },
      { fillColor: '#12345' },
      { align: 'justify' },
      { bold: true, evil: 'arbitrary-json' }, // unknown keys rejected (strict whitelist)
      { __proto__: null, injected: 1 },
    ]) {
      expect(() =>
        applyOperation(
          wb,
          baseOp('SET_CELL_STYLE', 1, {
            sheetId: 'sh1',
            address: { row: 0, column: 0 },
            oldStyleId: null,
            newStyleId: null,
            oldStyle: null,
            newStyle: bad,
          }),
        ),
      ).toThrow(/must be|unknown key/)
    }
  })

  it('SET_CELL_VALUE preserves an existing rich style', () => {
    const wb = newWorkbook()
    applyOperation(
      wb,
      baseOp('SET_CELL_STYLE', 1, {
        sheetId: 'sh1',
        address: { row: 0, column: 0 },
        oldStyleId: null,
        newStyleId: null,
        oldStyle: null,
        newStyle: RICH,
      }),
    )
    applyOperation(
      wb,
      baseOp('SET_CELL_VALUE', 2, {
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
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })?.style).toEqual(RICH)
  })
})

describe('style snapshot round-trip', () => {
  it('serialize → deserialize preserves style; unstyled cells omit the key', () => {
    const wb = newWorkbook()
    setCell(
      wb.sheets[0],
      { row: 0, column: 0 },
      {
        rawValue: 'x',
        formula: null,
        computedValue: { kind: 'string', value: 'x' },
        displayValue: 'x',
        valueType: 'string',
        styleId: null,
        style: RICH,
        numberFormat: null,
        error: null,
        updatedAt: NOW,
      },
    )
    setCell(
      wb.sheets[0],
      { row: 1, column: 0 },
      {
        rawValue: 'y',
        formula: null,
        computedValue: { kind: 'string', value: 'y' },
        displayValue: 'y',
        valueType: 'string',
        styleId: null,
        style: null,
        numberFormat: null,
        error: null,
        updatedAt: NOW,
      },
    )
    const snapshot = serializeWorkbook(wb)
    expect(snapshot.sheets[0].cells[0].style).toEqual(RICH)
    expect('style' in snapshot.sheets[0].cells[1]).toBe(false)
    const round = deserializeWorkbook(snapshot)
    expect(getCell(round.sheets[0], { row: 0, column: 0 })?.style).toEqual(RICH)
    expect(getCell(round.sheets[0], { row: 1, column: 0 })?.style).toBeNull()
  })

  it('validator rejects malformed style in a snapshot', () => {
    const base = serializeWorkbook(newWorkbook())
    const bad = {
      ...base,
      sheets: [
        {
          ...base.sheets[0],
          cells: [
            {
              row: 0,
              column: 0,
              rawValue: 'x',
              formula: null,
              computedValue: { kind: 'string' as const, value: 'x' },
              displayValue: 'x',
              valueType: 'string' as const,
              styleId: null,
              style: { fontSize: 999 },
              error: null,
              updatedAt: NOW,
            },
          ],
        },
      ],
    }
    expect(() => validateSnapshot(bad)).toThrow(SerializeError)
  })
})

describe('.xlsx style + typed-date round-trip', () => {
  it('round-trips bold/italic/size/colours/alignment', async () => {
    const wb = newWorkbook()
    setCell(
      wb.sheets[0],
      { row: 0, column: 0 },
      {
        rawValue: 'styled',
        formula: null,
        computedValue: { kind: 'string', value: 'styled' },
        displayValue: 'styled',
        valueType: 'string',
        styleId: null,
        style: RICH,
        numberFormat: null,
        error: null,
        updatedAt: NOW,
      },
    )
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    const style = getCell(restored.sheets[0], { row: 0, column: 0 })?.style
    expect(style?.bold).toBe(true)
    expect(style?.italic).toBe(true)
    expect(style?.textColor).toBe('#ff0000')
    expect(style?.fillColor).toBe('#222244')
    expect(style?.align).toBe('center')
    // px → pt → px round-trip within one rounding step.
    expect(Math.abs((style?.fontSize ?? 0) - 16)).toBeLessThanOrEqual(1)
  })

  it('date-formatted ISO strings export as typed Excel dates and re-import as dates', async () => {
    const wb = newWorkbook()
    setCell(
      wb.sheets[0],
      { row: 0, column: 0 },
      {
        rawValue: '2026-06-12',
        formula: null,
        computedValue: { kind: 'string', value: '2026-06-12' },
        displayValue: '2026-06-12',
        valueType: 'string',
        styleId: null,
        style: null,
        numberFormat: 'yyyy-mm-dd',
        error: null,
        updatedAt: NOW,
      },
    )
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored, diagnostics } = await xlsxToWorkbook(bytes)
    const cell = getCell(restored.sheets[0], { row: 0, column: 0 })
    // Import converts Date → ISO string with the date_converted diagnostic —
    // proof the export wrote a real date value, not text.
    expect(diagnostics.some((d) => d.code === 'xlsx.date_converted')).toBe(true)
    expect(cell?.computedValue).toEqual({ kind: 'string', value: expect.stringContaining('2026-06-12') })
    expect(cell?.numberFormat).toBe('yyyy-mm-dd')
  })

  it('plain strings that merely look like dates stay text when unformatted', async () => {
    const wb = newWorkbook()
    setCell(
      wb.sheets[0],
      { row: 0, column: 0 },
      {
        rawValue: '2026-06-12',
        formula: null,
        computedValue: { kind: 'string', value: '2026-06-12' },
        displayValue: '2026-06-12',
        valueType: 'string',
        styleId: null,
        style: null,
        numberFormat: null,
        error: null,
        updatedAt: NOW,
      },
    )
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored, diagnostics } = await xlsxToWorkbook(bytes)
    expect(diagnostics.some((d) => d.code === 'xlsx.date_converted')).toBe(false)
    expect(getCell(restored.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({
      kind: 'string',
      value: '2026-06-12',
    })
  })
})

describe('unknown style keys are rejected at every entry point (strict whitelist)', () => {
  it('PASTE_RANGE entries with unknown style keys throw', () => {
    const wb = newWorkbook()
    expect(() =>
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
                computedValue: { kind: 'string', value: 'x' },
                styleId: null,
                style: { bold: true, smuggled: { nested: 'payload' } },
              },
            },
          ],
          overwritten: [],
        }),
      ),
    ).toThrow(/unknown key/)
    // Nothing applied.
    expect(getCell(wb.sheets[0], { row: 0, column: 0 })).toBeNull()
  })

  it('snapshot validation rejects unknown style keys (blocks .xwbk/restore smuggling)', () => {
    const base = serializeWorkbook(newWorkbook())
    const bad = {
      ...base,
      sheets: [
        {
          ...base.sheets[0],
          cells: [
            {
              row: 0,
              column: 0,
              rawValue: 'x',
              formula: null,
              computedValue: { kind: 'string' as const, value: 'x' },
              displayValue: 'x',
              valueType: 'string' as const,
              styleId: null,
              style: { italic: true, exfil: 'data' },
              error: null,
              updatedAt: NOW,
            },
          ],
        },
      ],
    }
    expect(() => validateSnapshot(bad)).toThrow(SerializeError)
  })
})
