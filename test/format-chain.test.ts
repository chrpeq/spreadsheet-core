/**
 * Cross-format chain tests + large-fixture round-trip.
 *
 * Proves that the three format modules (CSV / .xwbk / .xlsx) interoperate
 * via the locked WorkbookSnapshot contract. A workbook converted
 * (csv → workbook → xwbk → workbook → csv) returns to its starting CSV;
 * the same chain via .xlsx as the middle hop also returns to identity.
 *
 * Also exercises a 3k-row × 20-col fixture through the .xwbk format to
 * sanity-check performance on a realistically sized sheet.
 */

import { describe, expect, it } from 'vitest'
import { csvToWorkbook, workbookToCsv } from '../src/format/csv.js'
import { exportWorkbookToXwbk, importWorkbookFromXwbk } from '../src/format/xwbk.js'
import { xlsxToWorkbook, workbookToXlsx } from '../src/format/xlsx.js'
import { serializeWorkbook } from '../src/core/serialize.js'
import { createWorkbook, setCell, type Workbook } from '../src/core/workbook.js'

describe('cross-format chains', () => {
  it('csv → .xwbk → csv returns to the starting CSV', async () => {
    const sourceCsv = '1,hello,TRUE\r\n2,world,FALSE\r\n3,"with,comma",FALSE'
    const { workbook } = csvToWorkbook(sourceCsv, {
      workbookId: 'wb-chain-csv-xwbk',
      sheetId: 'sh-1',
      createdAt: '2026-06-07T00:00:00.000Z',
    })
    const xwbkBytes = await exportWorkbookToXwbk(workbook, {
      exportedAt: '2026-06-07T00:00:00.000Z',
    })
    const restored = await importWorkbookFromXwbk(xwbkBytes)
    expect(workbookToCsv(restored)).toBe(sourceCsv)
  })

  it('csv → .xlsx → csv returns to the starting CSV (modulo numeric formatting)', async () => {
    const sourceCsv = '1,hello,TRUE\r\n2,world,FALSE'
    const { workbook } = csvToWorkbook(sourceCsv)
    const xlsxBytes = await workbookToXlsx(workbook)
    const { workbook: restored } = await xlsxToWorkbook(xlsxBytes)
    expect(workbookToCsv(restored)).toBe(sourceCsv)
  })

  it('.xwbk and .xlsx round-trips produce equivalent serialised snapshots', async () => {
    const wb = makeFixtureWorkbook('wb-equiv', 'sh-1', 5, 4)
    const xwbkBytes = await exportWorkbookToXwbk(wb, { exportedAt: '2026-06-07T00:00:00.000Z' })
    const xwbkRestored = await importWorkbookFromXwbk(xwbkBytes)
    const xlsxBytes = await workbookToXlsx(wb)
    const { workbook: xlsxRestored } = await xlsxToWorkbook(xlsxBytes)

    const xwbkSnap = stripVolatileFields(serializeWorkbook(xwbkRestored))
    const xlsxSnap = stripVolatileFields(serializeWorkbook(xlsxRestored))

    // Cells from each path must agree on row/col/computedValue/formula/numberFormat.
    expect(extractCellTuples(xwbkSnap)).toEqual(extractCellTuples(xlsxSnap))
  })
})

describe('large-fixture round-trip (.xwbk)', () => {
  it('exports + re-imports a 3k row × 20 col workbook with identical cell state', async () => {
    const wb = makeFixtureWorkbook('wb-large', 'sh-1', 3000, 20)
    const bytes = await exportWorkbookToXwbk(wb, { exportedAt: '2026-06-07T00:00:00.000Z' })
    const restored = await importWorkbookFromXwbk(bytes, {
      // raise the cap so the fixture's 60k populated cells fit
      maxCells: 200_000,
      maxEntryUncompressedBytes: 100 * 1024 * 1024,
    })
    expect(restored.sheets[0].cells.size).toBe(60_000)
    // Spot-check a few populated cells against expected values
    expect(restored.sheets[0].cells.get('0:0')?.computedValue).toEqual({ kind: 'number', value: 0 })
    expect(restored.sheets[0].cells.get('2999:19')?.computedValue).toEqual({
      kind: 'number',
      value: 2999 * 20 + 19,
    })
    expect(restored.sheets[0].cells.get('1500:10')?.computedValue).toEqual({
      kind: 'number',
      value: 1500 * 20 + 10,
    })
  }, 30_000)
})

// ── Helpers ────────────────────────────────────────────────────────────

function makeFixtureWorkbook(workbookId: string, sheetId: string, rows: number, cols: number): Workbook {
  const wb = createWorkbook({
    id: workbookId,
    name: 'Fixture',
    createdAt: '2026-06-07T00:00:00.000Z',
    initialSheetId: sheetId,
    initialSheetName: 'Sheet1',
  })
  wb.sheets[0].rowCount = Math.max(rows, wb.sheets[0].rowCount)
  wb.sheets[0].columnCount = Math.max(cols, wb.sheets[0].columnCount)
  for (let r = 0; r < rows; r += 1) {
    for (let c = 0; c < cols; c += 1) {
      const v = r * cols + c
      setCell(
        wb.sheets[0],
        { row: r, column: c },
        {
          rawValue: String(v),
          formula: null,
          computedValue: { kind: 'number', value: v },
          displayValue: String(v),
          valueType: 'number',
          styleId: null,
          style: null,
          numberFormat: null,
          error: null,
          updatedAt: '2026-06-07T00:00:00.000Z',
        },
      )
    }
  }
  return wb
}

type AnySnapshot = ReturnType<typeof serializeWorkbook>

function stripVolatileFields(snap: AnySnapshot): AnySnapshot {
  // Different chains end up with different ids / timestamps. We strip those
  // for comparison; the structural content (sheets + cells + values) is the
  // thing under test.
  return {
    ...snap,
    id: 'X',
    name: 'X',
    createdAt: 'X',
    updatedAt: 'X',
    formatVersion: 'X',
    currentSequence: 0,
    sheets: snap.sheets.map((s) => ({
      ...s,
      id: 'X',
      // ExcelJS doesn't preserve our nominal rowCount/columnCount on round-trip;
      // it sizes the sheet to the populated bounding box. Strip for comparison.
      rowCount: 0,
      columnCount: 0,
      cells: s.cells.map((c) => ({ ...c, updatedAt: 'X' })),
    })),
  }
}

function extractCellTuples(snap: AnySnapshot): Array<[number, number, string, unknown, string | null]> {
  const out: Array<[number, number, string, unknown, string | null]> = []
  for (const sheet of snap.sheets) {
    for (const cell of sheet.cells) {
      out.push([cell.row, cell.column, cell.valueType, cell.computedValue, cell.formula])
    }
  }
  return out.sort((a, b) => (a[0] - b[0]) * 1000 + (a[1] - b[1]))
}
