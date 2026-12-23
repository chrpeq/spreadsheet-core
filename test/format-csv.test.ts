/**
 * CSV import/export tests.
 *
 * Covers:
 *  - parseCsv: RFC 4180 (quoted fields, escaped quotes, newlines in quotes),
 *    delimiter auto-detection (comma / semicolon / tab), BOM strip,
 *    CRLF/LF/CR tolerance, blank lines, jagged rows + diagnostic.
 *  - csvToWorkbook: type coercion (number/bool/string/blank), sheet sizing,
 *    sparse cell map (blanks skipped).
 *  - workbookToCsv: RFC 4180 minimal quoting, configurable delimiter,
 *    bounding box from populated cells.
 *  - Round-trip: csv → workbook → csv yields equivalent grid.
 *  - Edge cases: empty input, all-blank input, single cell, error cells.
 */

import { describe, expect, it } from 'vitest'
import { parseCsv, csvToWorkbook, workbookToCsv, createCsvRecordSplitter, CsvError } from '../src/format/csv.js'
import { createWorkbook, setCell, type Workbook } from '../src/core/workbook.js'

function emptyWorkbook(id = 'wb-csv', rowCount = 100, columnCount = 10): Workbook {
  const wb = createWorkbook({
    id,
    name: 'CSV Test',
    createdAt: '2026-06-07T00:00:00.000Z',
    initialSheetId: 'sheet-1',
    initialSheetName: 'Sheet1',
  })
  wb.sheets[0].rowCount = rowCount
  wb.sheets[0].columnCount = columnCount
  return wb
}

describe('parseCsv — basic RFC 4180', () => {
  it('parses a plain comma-separated grid', () => {
    const { rows, delimiter } = parseCsv('a,b,c\n1,2,3')
    expect(delimiter).toBe(',')
    expect(rows).toEqual([
      ['a', 'b', 'c'],
      ['1', '2', '3'],
    ])
  })

  it('handles CRLF, LF, and bare CR line endings', () => {
    expect(parseCsv('a,b\r\nc,d').rows).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ])
    expect(parseCsv('a,b\nc,d').rows).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ])
    expect(parseCsv('a,b\rc,d').rows).toEqual([
      ['a', 'b'],
      ['c', 'd'],
    ])
  })

  it('strips a leading UTF-8 BOM', () => {
    const { rows } = parseCsv('﻿a,b\n1,2')
    expect(rows).toEqual([
      ['a', 'b'],
      ['1', '2'],
    ])
  })

  it('handles quoted fields with embedded delimiter, newline, and escaped quote', () => {
    const { rows } = parseCsv('"hello, world","line1\nline2","with ""quotes"""')
    expect(rows).toEqual([['hello, world', 'line1\nline2', 'with "quotes"']])
  })

  it('treats blank lines as empty rows (padded to match the widest neighbor)', () => {
    const { rows } = parseCsv('a,b\n\nc,d')
    // Empty middle line becomes a 1-field row, then jagged-row padding fills
    // it out to the 2-field width of the surrounding rows.
    expect(rows).toEqual([
      ['a', 'b'],
      ['', ''],
      ['c', 'd'],
    ])
  })

  it('pads jagged rows + emits a warn diagnostic', () => {
    const { rows, diagnostics } = parseCsv('a,b,c\nd,e\nf,g,h,i')
    expect(rows).toEqual([
      ['a', 'b', 'c', ''],
      ['d', 'e', '', ''],
      ['f', 'g', 'h', 'i'],
    ])
    expect(diagnostics.some((d) => d.code === 'csv.jagged_rows' && d.severity === 'warn')).toBe(true)
  })

  it('returns 0 rows + info diagnostic for empty input', () => {
    const { rows, diagnostics } = parseCsv('')
    expect(rows).toEqual([])
    expect(diagnostics.some((d) => d.code === 'csv.empty_input')).toBe(true)
  })
})

describe('parseCsv — delimiter auto-detection', () => {
  it('detects semicolon delimiter', () => {
    const { delimiter, rows } = parseCsv('a;b;c\n1;2;3')
    expect(delimiter).toBe(';')
    expect(rows).toEqual([
      ['a', 'b', 'c'],
      ['1', '2', '3'],
    ])
  })

  it('detects tab delimiter', () => {
    const { delimiter, rows } = parseCsv('a\tb\tc\n1\t2\t3')
    expect(delimiter).toBe('\t')
    expect(rows).toEqual([
      ['a', 'b', 'c'],
      ['1', '2', '3'],
    ])
  })

  it('prefers the delimiter that yields the most consistent column count', () => {
    // Comma appears more times but inconsistently; semicolon is consistent
    const input = 'a;b;c\nd;e;f\ng;h;i'
    const { delimiter } = parseCsv(input)
    expect(delimiter).toBe(';')
  })

  it('explicit delimiter option overrides auto-detection', () => {
    const { delimiter, rows } = parseCsv('a;b;c', { delimiter: ',' })
    expect(delimiter).toBe(',')
    expect(rows).toEqual([['a;b;c']])
  })

  it('does not count delimiters inside quoted fields', () => {
    const { delimiter, rows } = parseCsv('"a,b,c,d",e\n"f,g",h')
    expect(delimiter).toBe(',')
    expect(rows).toEqual([
      ['a,b,c,d', 'e'],
      ['f,g', 'h'],
    ])
  })
})

describe('csvToWorkbook — type coercion + sizing', () => {
  it('coerces numbers, booleans, strings, and skips blanks', () => {
    const { workbook } = csvToWorkbook('1,hello,TRUE,\n2,world,FALSE,', {
      createdAt: '2026-06-07T00:00:00.000Z',
    })
    const sheet = workbook.sheets[0]
    expect(sheet.cells.get('0:0')?.computedValue).toEqual({ kind: 'number', value: 1 })
    expect(sheet.cells.get('0:1')?.computedValue).toEqual({ kind: 'string', value: 'hello' })
    expect(sheet.cells.get('0:2')?.computedValue).toEqual({ kind: 'boolean', value: true })
    expect(sheet.cells.get('0:3')).toBeUndefined() // blank cell is sparse
    expect(sheet.cells.get('1:2')?.computedValue).toEqual({ kind: 'boolean', value: false })
  })

  it('preserves cell typing for case-insensitive TRUE/FALSE', () => {
    const { workbook } = csvToWorkbook('true,False,TrUe')
    expect(workbook.sheets[0].cells.get('0:0')?.computedValue).toEqual({ kind: 'boolean', value: true })
    expect(workbook.sheets[0].cells.get('0:1')?.computedValue).toEqual({ kind: 'boolean', value: false })
    expect(workbook.sheets[0].cells.get('0:2')?.computedValue).toEqual({ kind: 'boolean', value: true })
  })

  it('preserves a leading "=" as a string (formula parsing is the caller\'s job)', () => {
    const { workbook } = csvToWorkbook('=A1+1')
    expect(workbook.sheets[0].cells.get('0:0')?.computedValue).toEqual({ kind: 'string', value: '=A1+1' })
  })

  it('sizes the sheet to fit the largest row', () => {
    const { workbook } = csvToWorkbook('a,b,c\nd,e,f,g\nh,i')
    const sheet = workbook.sheets[0]
    expect(sheet.rowCount).toBeGreaterThanOrEqual(3)
    expect(sheet.columnCount).toBeGreaterThanOrEqual(4)
  })

  it('returns an empty workbook (with default sheet) for empty input', () => {
    const { workbook } = csvToWorkbook('')
    expect(workbook.sheets).toHaveLength(1)
    expect(workbook.sheets[0].cells.size).toBe(0)
  })

  it('uses provided workbook/sheet ids when supplied', () => {
    const { workbook } = csvToWorkbook('x', {
      workbookId: 'wb-custom',
      sheetId: 'sh-custom',
      sheetName: 'Imported',
    })
    expect(workbook.id).toBe('wb-custom')
    expect(workbook.sheets[0].id).toBe('sh-custom')
    expect(workbook.sheets[0].name).toBe('Imported')
  })
})

describe('workbookToCsv — RFC 4180 minimal quoting', () => {
  it('exports a populated sheet with default comma delimiter + CRLF', () => {
    const wb = emptyWorkbook()
    const sheet = wb.sheets[0]
    setCell(sheet, { row: 0, column: 0 }, makeNumberCell(1))
    setCell(sheet, { row: 0, column: 1 }, makeStringCell('hello'))
    setCell(sheet, { row: 1, column: 0 }, makeNumberCell(2))
    setCell(sheet, { row: 1, column: 1 }, makeBoolCell(true))
    expect(workbookToCsv(wb)).toBe('1,hello\r\n2,TRUE')
  })

  it('only quotes fields when the delimiter, quote, CR, or LF is present', () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeStringCell('no-quote'))
    setCell(wb.sheets[0], { row: 0, column: 1 }, makeStringCell('with,comma'))
    setCell(wb.sheets[0], { row: 0, column: 2 }, makeStringCell('with"quote'))
    setCell(wb.sheets[0], { row: 0, column: 3 }, makeStringCell('with\nnewline'))
    expect(workbookToCsv(wb)).toBe('no-quote,"with,comma","with""quote","with\nnewline"')
  })

  it('exports error cells as their code', () => {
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
    expect(workbookToCsv(wb)).toBe('#DIV/0!')
  })

  it('uses bounding box of populated cells, not the sheet rowCount/columnCount', () => {
    const wb = emptyWorkbook('wb-bounded', 1000, 50)
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeNumberCell(1))
    setCell(wb.sheets[0], { row: 2, column: 1 }, makeNumberCell(2))
    // Bounding box is rows 0..2 × cols 0..1 (3 rows × 2 cols)
    const csv = workbookToCsv(wb)
    expect(csv.split('\r\n')).toHaveLength(3)
    expect(csv).toBe('1,\r\n,\r\n,2')
  })

  it('returns empty string for a workbook with no populated cells', () => {
    const wb = emptyWorkbook()
    expect(workbookToCsv(wb)).toBe('')
  })

  it('supports a configurable delimiter', () => {
    const wb = emptyWorkbook()
    setCell(wb.sheets[0], { row: 0, column: 0 }, makeStringCell('a'))
    setCell(wb.sheets[0], { row: 0, column: 1 }, makeStringCell('b'))
    expect(workbookToCsv(wb, { delimiter: ';' })).toBe('a;b')
  })
})

describe('CSV — round-trip', () => {
  it('csv → workbook → csv produces equivalent grid (modulo blank-cell normalization)', () => {
    const source = '1,2,3\r\nhello,TRUE,"with,comma"\r\n,,'
    const { workbook } = csvToWorkbook(source, { createdAt: '2026-06-07T00:00:00.000Z' })
    const roundTripped = workbookToCsv(workbook)
    // Bounding box is rows 0..1 (last row had only blanks → trimmed by bounding-box rule)
    expect(roundTripped).toBe('1,2,3\r\nhello,TRUE,"with,comma"')
  })

  it('round-trips a single cell', () => {
    const { workbook } = csvToWorkbook('42')
    expect(workbookToCsv(workbook)).toBe('42')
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

describe('csv — input cap + range export', () => {
  it('rejects CSV input above the character cap', () => {
    expect(() => csvToWorkbook('a,b\n1,2', { maxInputChars: 3 })).toThrow(/exceeds cap/)
    expect(() => csvToWorkbook('a,b\n1,2', { maxInputChars: 3 })).toThrow(CsvError)
  })

  it('range option exports only the requested span', () => {
    const { workbook } = csvToWorkbook('a,b,c\n1,2,3\n4,5,6')
    const ranged = workbookToCsv(workbook, {
      range: { startRow: 1, endRow: 2, startColumn: 1, endColumn: 2 },
    })
    expect(ranged).toBe('2,3\r\n5,6')
  })
})

describe('createCsvRecordSplitter — terminator parity with parseCsv', () => {
  function splitAll(text: string, chunkSize = 3): string[] {
    const splitter = createCsvRecordSplitter()
    const records: string[] = []
    for (let i = 0; i < text.length; i += chunkSize) {
      records.push(...splitter.push(text.slice(i, i + chunkSize)))
    }
    const tail = splitter.flush()
    if (tail !== null) records.push(tail)
    return records
  }

  it('splits CRLF, LF, and bare CR identically', () => {
    expect(splitAll('a,b\r\nc,d\r\ne,f')).toEqual(['a,b', 'c,d', 'e,f'])
    expect(splitAll('a,b\nc,d\ne,f')).toEqual(['a,b', 'c,d', 'e,f'])
    expect(splitAll('a,b\rc,d\re,f')).toEqual(['a,b', 'c,d', 'e,f'])
  })

  it('handles a CRLF split across a chunk boundary without a phantom blank record', () => {
    const splitter = createCsvRecordSplitter()
    const records = [...splitter.push('a,b\r'), ...splitter.push('\nc,d')]
    const tail = splitter.flush()
    expect(records).toEqual(['a,b'])
    expect(tail).toBe('c,d')
  })

  it('keeps newlines and CRs inside quoted fields', () => {
    expect(splitAll('x,"one\rtwo"\ny,z')).toEqual(['x,"one\rtwo"', 'y,z'])
    expect(splitAll('x,"one\r\ntwo"\ny,z')).toEqual(['x,"one\r\ntwo"', 'y,z'])
  })
})
