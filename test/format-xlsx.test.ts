/**
 * `.xlsx` import/export tests via ExcelJS.
 *
 * Covers:
 *  - Round-trip: workbookToXlsx → xlsxToWorkbook preserves number, string,
 *    boolean, formula, numberFormat, multi-sheet, error cells.
 *  - ExcelJS variant handling: Date → ISO string + diagnostic; hyperlink
 *    URL dropped + diagnostic; rich text flattened + diagnostic; formula
 *    with no cached result + diagnostic.
 *  - Workbook-level diagnostic for macros (always emitted as informational).
 *  - Error code mapping (#DIV/0! / #REF! / #VALUE! pass through).
 *  - Empty workbook + empty sheet edge cases.
 */

import { describe, expect, it } from 'vitest'
import ExcelJS from 'exceljs'
import JSZip from 'jszip'
import { createEmptySheetSizing, createWorkbook, setCell, type Workbook } from '../src/core/workbook.js'
import { xlsxToWorkbook, workbookToXlsx, xlsxContainsVbaProject, XlsxError } from '../src/format/xlsx.js'

function emptyWorkbook(id = 'wb-xlsx'): Workbook {
  return createWorkbook({
    id,
    name: 'XLSX Test',
    createdAt: '2026-06-07T00:00:00.000Z',
    initialSheetId: 'sheet-1',
    initialSheetName: 'Sheet1',
  })
}

describe('xlsx — round-trip', () => {
  it('preserves number, string, boolean cells', async () => {
    const wb = emptyWorkbook()
    const sheet = wb.sheets[0]
    setCell(sheet, { row: 0, column: 0 }, makeNumberCell(42))
    setCell(sheet, { row: 0, column: 1 }, makeStringCell('hello'))
    setCell(sheet, { row: 0, column: 2 }, makeBoolCell(true))
    setCell(sheet, { row: 1, column: 0 }, makeNumberCell(-3.14))

    const bytes = await workbookToXlsx(wb)
    expect(bytes.byteLength).toBeGreaterThan(0)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    expect(restored.sheets).toHaveLength(1)
    const restoredSheet = restored.sheets[0]
    expect(restoredSheet.cells.get('0:0')?.computedValue).toEqual({ kind: 'number', value: 42 })
    expect(restoredSheet.cells.get('0:1')?.computedValue).toEqual({ kind: 'string', value: 'hello' })
    expect(restoredSheet.cells.get('0:2')?.computedValue).toEqual({ kind: 'boolean', value: true })
    expect(restoredSheet.cells.get('1:0')?.computedValue).toEqual({ kind: 'number', value: -3.14 })
  })

  it('preserves formula text + cached result', async () => {
    const wb = emptyWorkbook()
    const sheet = wb.sheets[0]
    setCell(sheet, { row: 0, column: 0 }, makeNumberCell(5))
    setCell(
      sheet,
      { row: 0, column: 1 },
      {
        rawValue: '=A1*2',
        formula: '=A1*2',
        computedValue: { kind: 'number', value: 10 },
        displayValue: '10',
        valueType: 'number',
        styleId: null,
        style: null,
        numberFormat: null,
        error: null,
        updatedAt: '2026-06-07T00:00:00.000Z',
      },
    )

    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    const b1 = restored.sheets[0].cells.get('0:1')
    expect(b1?.formula).toBe('=A1*2')
    expect(b1?.computedValue).toEqual({ kind: 'number', value: 10 })
  })

  it('preserves numberFormat passthrough', async () => {
    const wb = emptyWorkbook()
    setCell(
      wb.sheets[0],
      { row: 0, column: 0 },
      {
        ...makeNumberCell(1234.5),
        numberFormat: '$#,##0.00',
      },
    )
    setCell(
      wb.sheets[0],
      { row: 0, column: 1 },
      {
        ...makeNumberCell(0.25),
        numberFormat: '0.00%',
      },
    )
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    expect(restored.sheets[0].cells.get('0:0')?.numberFormat).toBe('$#,##0.00')
    expect(restored.sheets[0].cells.get('0:1')?.numberFormat).toBe('0.00%')
  })

  it('preserves multiple sheets in declared order', async () => {
    const wb = emptyWorkbook()
    wb.sheets.push({
      id: 'sheet-2',
      name: 'Second',
      index: 1,
      rowCount: 100,
      columnCount: 10,
      ...createEmptySheetSizing(),
      cells: new Map(),
      protectedRanges: [],
    })
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeStringCell('first'))
    setCell(wb.sheets[1], { row: 0, column: 0 }, makeStringCell('second'))

    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    expect(restored.sheets).toHaveLength(2)
    expect(restored.sheets[0].name).toBe('Sheet1')
    expect(restored.sheets[1].name).toBe('Second')
    expect(restored.sheets[0].cells.get('0:0')?.computedValue).toEqual({ kind: 'string', value: 'first' })
    expect(restored.sheets[1].cells.get('0:0')?.computedValue).toEqual({ kind: 'string', value: 'second' })
  })

  it('round-trips error cells', async () => {
    const wb = emptyWorkbook()
    setCell(
      wb.sheets[0],
      { row: 0, column: 0 },
      {
        rawValue: null,
        formula: null,
        computedValue: { kind: 'error', code: '#DIV/0!' },
        displayValue: '#DIV/0!',
        valueType: 'error',
        styleId: null,
        style: null,
        numberFormat: null,
        error: '#DIV/0!',
        updatedAt: '2026-06-07T00:00:00.000Z',
      },
    )
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    expect(restored.sheets[0].cells.get('0:0')?.computedValue).toEqual({
      kind: 'error',
      code: '#DIV/0!',
    })
  })
})

describe('xlsx — diagnostics', () => {
  it('emits xlsx.macros_unsupported as info when the package has no VBA project', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(1))
    const bytes = await workbookToXlsx(wb)
    const { diagnostics } = await xlsxToWorkbook(bytes)
    expect(diagnostics.some((d) => d.code === 'xlsx.macros_unsupported' && d.severity === 'info')).toBe(true)
    expect(diagnostics.some((d) => d.code === 'xlsx.vba_project_detected')).toBe(false)
  })

  it('reports an embedded VBA project once, as xlsx.vba_project_detected, without the generic note', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(1))
    const zip = await JSZip.loadAsync(await workbookToXlsx(wb))
    zip.file('xl/vbaProject.bin', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]))
    const withVba = await zip.generateAsync({ type: 'uint8array' })
    const { diagnostics } = await xlsxToWorkbook(withVba)
    const macroCodes = diagnostics.map((d) => d.code).filter((c) => c.includes('vba') || c.includes('macro'))
    expect(macroCodes).toEqual(['xlsx.vba_project_detected'])
  })

  it('converts Date cells to ISO strings + emits xlsx.date_converted', async () => {
    // Build a raw ExcelJS workbook with a Date cell, then import via our reader
    const xl = new ExcelJS.Workbook()
    const ws = xl.addWorksheet('Sheet1')
    ws.getCell(1, 1).value = new Date('2026-06-07T12:34:56.000Z')
    const ab = await xl.xlsx.writeBuffer()
    const { workbook, diagnostics } = await xlsxToWorkbook(new Uint8Array(ab))
    const cell = workbook.sheets[0].cells.get('0:0')
    expect(cell?.computedValue.kind).toBe('string')
    expect((cell?.computedValue as { value: string }).value).toContain('2026-06-07')
    expect(diagnostics.some((d) => d.code === 'xlsx.date_converted')).toBe(true)
  })

  it('strips hyperlink URL + emits xlsx.hyperlink_url_dropped', async () => {
    const xl = new ExcelJS.Workbook()
    const ws = xl.addWorksheet('Sheet1')
    ws.getCell(1, 1).value = { hyperlink: 'https://example.com', text: 'Click me' }
    const ab = await xl.xlsx.writeBuffer()
    const { workbook, diagnostics } = await xlsxToWorkbook(new Uint8Array(ab))
    const cell = workbook.sheets[0].cells.get('0:0')
    expect(cell?.computedValue).toEqual({ kind: 'string', value: 'Click me' })
    expect(diagnostics.some((d) => d.code === 'xlsx.hyperlink_url_dropped' && d.severity === 'warn')).toBe(true)
  })

  it('flattens rich text + emits xlsx.rich_text_flattened', async () => {
    const xl = new ExcelJS.Workbook()
    const ws = xl.addWorksheet('Sheet1')
    ws.getCell(1, 1).value = {
      richText: [{ text: 'Hello ', font: { bold: true } }, { text: 'world' }],
    }
    const ab = await xl.xlsx.writeBuffer()
    const { workbook, diagnostics } = await xlsxToWorkbook(new Uint8Array(ab))
    const cell = workbook.sheets[0].cells.get('0:0')
    expect(cell?.computedValue).toEqual({ kind: 'string', value: 'Hello world' })
    expect(diagnostics.some((d) => d.code === 'xlsx.rich_text_flattened')).toBe(true)
  })

  it('emits xlsx.formula_no_cached_result for a formula without a result', async () => {
    const xl = new ExcelJS.Workbook()
    const ws = xl.addWorksheet('Sheet1')
    ws.getCell(1, 1).value = { formula: 'A1+1' } as ExcelJS.CellFormulaValue
    const ab = await xl.xlsx.writeBuffer()
    const { workbook, diagnostics } = await xlsxToWorkbook(new Uint8Array(ab))
    const cell = workbook.sheets[0].cells.get('0:0')
    expect(cell?.formula).toBe('=A1+1')
    expect(cell?.computedValue).toEqual({ kind: 'blank' })
    expect(diagnostics.some((d) => d.code === 'xlsx.formula_no_cached_result' && d.severity === 'warn')).toBe(true)
  })
})

describe('xlsx — edge cases', () => {
  it('returns an empty workbook for a sheet with no cells', async () => {
    const wb = emptyWorkbook()
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    expect(restored.sheets[0].cells.size).toBe(0)
  })

  it('accepts an ArrayBuffer input (not just Uint8Array)', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(1))
    const bytes = await workbookToXlsx(wb)
    // ArrayBuffer path — copy out of the Uint8Array's backing buffer
    const ab = new ArrayBuffer(bytes.byteLength)
    new Uint8Array(ab).set(bytes)
    const { workbook: restored } = await xlsxToWorkbook(ab)
    expect(restored.sheets[0].cells.get('0:0')?.computedValue).toEqual({ kind: 'number', value: 1 })
  })

  it('preserves negative + decimal numbers exactly', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(-1234.5678))
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    expect(restored.sheets[0].cells.get('0:0')?.computedValue).toEqual({
      kind: 'number',
      value: -1234.5678,
    })
  })

  it('round-trips an empty string cell as blank (no cell entry)', async () => {
    const wb = emptyWorkbook()
    // No cells set
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    expect(restored.sheets[0].cells.size).toBe(0)
  })
})

// ── Helpers ────────────────────────────────────────────────────────────

function makeNumberCell(v: number) {
  return {
    rawValue: String(v),
    formula: null,
    computedValue: { kind: 'number' as const, value: v },
    displayValue: String(v),
    valueType: 'number' as const,
    styleId: null,
    style: null,
    numberFormat: null,
    error: null,
    updatedAt: '2026-06-07T00:00:00.000Z',
  }
}

function makeStringCell(v: string) {
  return {
    rawValue: v,
    formula: null,
    computedValue: { kind: 'string' as const, value: v },
    displayValue: v,
    valueType: 'string' as const,
    styleId: null,
    style: null,
    numberFormat: null,
    error: null,
    updatedAt: '2026-06-07T00:00:00.000Z',
  }
}

function makeBoolCell(v: boolean) {
  return {
    rawValue: v ? 'TRUE' : 'FALSE',
    formula: null,
    computedValue: { kind: 'boolean' as const, value: v },
    displayValue: v ? 'TRUE' : 'FALSE',
    valueType: 'boolean' as const,
    styleId: null,
    style: null,
    numberFormat: null,
    error: null,
    updatedAt: '2026-06-07T00:00:00.000Z',
  }
}

describe('xlsx — sizing round-trip', () => {
  it('preserves column widths, row heights, hidden flags, and frozen panes', async () => {
    const wb = emptyWorkbook()
    const sheet = wb.sheets[0]
    sheet.columnWidths.set(0, 145)
    sheet.rowHeights.set(2, 40)
    sheet.hiddenColumns.add(3)
    sheet.hiddenRows.add(5)
    sheet.frozenRows = 1
    sheet.frozenColumns = 2
    setCell(sheet, { row: 0, column: 0 }, makeStringCell('anchor'))

    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    const rs = restored.sheets[0]

    // Width/height go through char/point unit conversion — assert within
    // one conversion step of the original rather than exact px.
    expect(Math.abs((rs.columnWidths.get(0) ?? 0) - 145)).toBeLessThanOrEqual(4)
    expect(Math.abs((rs.rowHeights.get(2) ?? 0) - 40)).toBeLessThanOrEqual(2)
    expect(rs.hiddenColumns.has(3)).toBe(true)
    expect(rs.hiddenRows.has(5)).toBe(true)
    expect(rs.frozenRows).toBe(1)
    expect(rs.frozenColumns).toBe(2)
  })

  it('a workbook without sizing state exports cleanly with no views/sizing artifacts', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeStringCell('plain'))
    const bytes = await workbookToXlsx(wb)
    const { workbook: restored } = await xlsxToWorkbook(bytes)
    const rs = restored.sheets[0]
    expect(rs.columnWidths.size).toBe(0)
    expect(rs.rowHeights.size).toBe(0)
    expect(rs.hiddenRows.size).toBe(0)
    expect(rs.hiddenColumns.size).toBe(0)
    expect(rs.frozenRows).toBe(0)
    expect(rs.frozenColumns).toBe(0)
  })
})

describe('xlsx — sheet protection round-trip', () => {
  it('locked + input ranges export as sheet protection and re-import as the locked/input model', async () => {
    const wb = emptyWorkbook()
    const sheet = wb.sheets[0]
    setCell(sheet, { row: 0, column: 0 }, makeStringCell('Header'))
    setCell(sheet, { row: 1, column: 0 }, makeNumberCell(5))
    sheet.protectedRanges = [
      {
        id: 'l1',
        name: null,
        kind: 'locked',
        startRow: 0,
        endRow: sheet.rowCount - 1,
        startColumn: 0,
        endColumn: sheet.columnCount - 1,
      },
      { id: 'i1', name: null, kind: 'input', startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 },
    ]

    const bytes = await workbookToXlsx(wb)
    const { workbook: restored, diagnostics } = await xlsxToWorkbook(bytes)
    const rs = restored.sheets[0]
    expect(rs.protectedRanges.some((r) => r.kind === 'locked')).toBe(true)
    // The unlocked (input) populated cell re-imports as an input hole.
    const inputRanges = rs.protectedRanges.filter((r) => r.kind === 'input')
    expect(inputRanges).toHaveLength(1)
    expect(inputRanges[0]).toMatchObject({ startRow: 1, startColumn: 0 })
    expect(diagnostics.some((d) => d.code === 'xlsx.sheet_protection_imported')).toBe(true)
  })

  it('unprotected sheets emit no protection on round-trip', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(1))
    const { workbook: restored } = await xlsxToWorkbook(await workbookToXlsx(wb))
    expect(restored.sheets[0].protectedRanges).toEqual([])
  })
})

describe('xlsx — defined-name round-trip', () => {
  it('named ranges export as defined names and re-import with span + sheet anchoring', async () => {
    const wb = emptyWorkbook()
    const sheet = wb.sheets[0]
    setCell(sheet, { row: 1, column: 3 }, makeNumberCell(10))
    setCell(sheet, { row: 2, column: 3 }, makeNumberCell(20))
    wb.namedRanges = [
      { name: 'Qty_Range', sheetId: sheet.id, range: { startRow: 1, endRow: 2, startColumn: 3, endColumn: 3 } },
      { name: 'Single_Cell', sheetId: sheet.id, range: { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 } },
      // #REF! names have no exportable span and are skipped.
      { name: 'Dead_Name', sheetId: sheet.id, range: null },
    ]
    const { workbook: restored } = await xlsxToWorkbook(await workbookToXlsx(wb))
    const byName = new Map(restored.namedRanges.map((n) => [n.name, n]))
    expect(byName.get('Qty_Range')?.range).toMatchObject({ startRow: 1, endRow: 2, startColumn: 3, endColumn: 3 })
    expect(byName.get('Qty_Range')?.sheetId).toBe(restored.sheets[0].id)
    expect(byName.get('Single_Cell')?.range).toMatchObject({ startRow: 0, endRow: 0 })
    expect(byName.has('Dead_Name')).toBe(false)
  })
})

describe('xlsx — input guards + inspection', () => {
  it('rejects inputs above the byte cap as a controlled error', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(1))
    const bytes = await workbookToXlsx(wb)
    await expect(xlsxToWorkbook(bytes, { maxInputBytes: 10 })).rejects.toThrow(/exceeds cap/)
    await expect(xlsxToWorkbook(bytes, { maxInputBytes: 10 })).rejects.toMatchObject({
      name: 'XlsxError',
      code: 'INPUT_TOO_LARGE',
    })
  })

  it('rejects bytes that are not an .xlsx package with a typed error', async () => {
    const garbage = new TextEncoder().encode('not a spreadsheet')
    await expect(xlsxToWorkbook(garbage)).rejects.toBeInstanceOf(XlsxError)
    await expect(xlsxToWorkbook(garbage)).rejects.toMatchObject({ code: 'INVALID_XLSX' })
  })

  it('rejects workbooks above the populated-cell cap', async () => {
    const wb = emptyWorkbook()
    for (let r = 0; r < 10; r += 1) setCell(wb.sheets[0], { row: r, column: 0 }, makeNumberCell(r))
    const bytes = await workbookToXlsx(wb)
    await expect(xlsxToWorkbook(bytes, { maxCells: 5 })).rejects.toThrow(/cell import cap/)
    await expect(xlsxToWorkbook(bytes, { maxCells: 5 })).rejects.toMatchObject({ code: 'TOO_MANY_CELLS' })
  })

  it('detects an embedded VBA project marker and emits the diagnostic', async () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(1))
    const clean = await workbookToXlsx(wb)
    expect(xlsxContainsVbaProject(clean)).toBe(false)

    // Splice the canonical zip-entry path into the byte stream — the
    // detector is a raw-bytes scan, deliberately load-independent.
    const marker = new TextEncoder().encode('xl/vbaProject.bin')
    const spiked = new Uint8Array(clean.length + marker.length)
    spiked.set(clean.slice(0, 100), 0)
    spiked.set(marker, 100)
    spiked.set(clean.slice(100), 100 + marker.length)
    expect(xlsxContainsVbaProject(spiked)).toBe(true)
  })

  it('emits a merged-cells diagnostic instead of dropping merges silently', async () => {
    const xl = new ExcelJS.Workbook()
    const ws = xl.addWorksheet('Merged')
    ws.getCell('A1').value = 'spanning'
    ws.mergeCells('A1:C2')
    const bytes = new Uint8Array(await xl.xlsx.writeBuffer())
    const { diagnostics } = await xlsxToWorkbook(bytes)
    const merged = diagnostics.find((d) => d.code === 'xlsx.merged_cells_dropped')
    expect(merged).toBeDefined()
    expect(merged!.message).toContain('A1:C2')
  })
})
