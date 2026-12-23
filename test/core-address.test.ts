import { describe, expect, it } from 'vitest'
import {
  AddressError,
  columnIndexToLabel,
  columnLabelToIndex,
  formatA1,
  formatRange,
  iterateRange,
  normalizeRange,
  parseA1,
  parseA1Detailed,
  parseRange,
  parseSheetReference,
  rangeContains,
  formatSheetReference,
} from '../src/core/address.js'

describe('address: column index <-> label', () => {
  it.each([
    [0, 'A'],
    [1, 'B'],
    [25, 'Z'],
    [26, 'AA'],
    [27, 'AB'],
    [51, 'AZ'],
    [52, 'BA'],
    [701, 'ZZ'],
    [702, 'AAA'],
  ])('index %i <-> label %s', (index, label) => {
    expect(columnIndexToLabel(index)).toBe(label)
    expect(columnLabelToIndex(label)).toBe(index)
  })

  it('rejects negative index', () => {
    expect(() => columnIndexToLabel(-1)).toThrow(AddressError)
  })

  it('rejects non-alpha label', () => {
    expect(() => columnLabelToIndex('A1')).toThrow(AddressError)
    expect(() => columnLabelToIndex('')).toThrow(AddressError)
    expect(() => columnLabelToIndex('A1A')).toThrow(AddressError)
  })

  it('label round-trips through 5000 indices', () => {
    for (let i = 0; i < 5000; i++) {
      const label = columnIndexToLabel(i)
      expect(columnLabelToIndex(label)).toBe(i)
    }
  })
})

describe('address: A1 parse + format', () => {
  it('parses A1 to {row,column}', () => {
    expect(parseA1('A1')).toEqual({ row: 0, column: 0 })
    expect(parseA1('B2')).toEqual({ row: 1, column: 1 })
    expect(parseA1('AA10')).toEqual({ row: 9, column: 26 })
  })

  it('formats {row,column} to A1', () => {
    expect(formatA1({ row: 0, column: 0 })).toBe('A1')
    expect(formatA1({ row: 9, column: 26 })).toBe('AA10')
  })

  it('round-trips A1 through case-insensitive and absolute markers', () => {
    expect(parseA1('a1')).toEqual({ row: 0, column: 0 })
    expect(parseA1('$B$2')).toEqual({ row: 1, column: 1 })
    expect(parseA1('$B2')).toEqual({ row: 1, column: 1 })
    expect(parseA1('B$2')).toEqual({ row: 1, column: 1 })
  })

  it('parseA1Detailed reports absolute flags', () => {
    expect(parseA1Detailed('$B$2')).toMatchObject({
      address: { row: 1, column: 1 },
      columnAbsolute: true,
      rowAbsolute: true,
    })
    expect(parseA1Detailed('B$2')).toMatchObject({ columnAbsolute: false, rowAbsolute: true })
    expect(parseA1Detailed('$B2')).toMatchObject({ columnAbsolute: true, rowAbsolute: false })
    expect(parseA1Detailed('B2')).toMatchObject({ columnAbsolute: false, rowAbsolute: false })
  })

  it('rejects garbage', () => {
    expect(() => parseA1('')).toThrow(AddressError)
    expect(() => parseA1('1A')).toThrow(AddressError)
    expect(() => parseA1('A0')).toThrow(AddressError)
  })
})

describe('address: range parse + format', () => {
  it('parses single-cell range', () => {
    expect(parseRange('B2')).toEqual({ start: { row: 1, column: 1 }, end: { row: 1, column: 1 } })
  })

  it('parses multi-cell range and normalizes corners', () => {
    expect(parseRange('A1:C3')).toEqual({
      start: { row: 0, column: 0 },
      end: { row: 2, column: 2 },
    })
    expect(parseRange('C3:A1')).toEqual({
      start: { row: 0, column: 0 },
      end: { row: 2, column: 2 },
    })
  })

  it('formats ranges and collapses single-cell to A1', () => {
    expect(formatRange({ start: { row: 0, column: 0 }, end: { row: 2, column: 2 } })).toBe('A1:C3')
    expect(formatRange({ start: { row: 1, column: 1 }, end: { row: 1, column: 1 } })).toBe('B2')
  })

  it('normalizeRange swaps reversed corners', () => {
    expect(normalizeRange({ start: { row: 5, column: 5 }, end: { row: 1, column: 1 } })).toEqual({
      start: { row: 1, column: 1 },
      end: { row: 5, column: 5 },
    })
  })

  it('iterateRange yields cells in row-major order', () => {
    const cells = Array.from(iterateRange({ start: { row: 0, column: 0 }, end: { row: 1, column: 1 } }))
    expect(cells).toEqual([
      { row: 0, column: 0 },
      { row: 0, column: 1 },
      { row: 1, column: 0 },
      { row: 1, column: 1 },
    ])
  })

  it('rangeContains', () => {
    const range = { start: { row: 0, column: 0 }, end: { row: 2, column: 2 } }
    expect(rangeContains(range, { row: 1, column: 1 })).toBe(true)
    expect(rangeContains(range, { row: 3, column: 1 })).toBe(false)
  })
})

describe('address: sheet references', () => {
  it('parses bare A1 (no sheet)', () => {
    const ref = parseSheetReference('B2')
    expect(ref).toEqual({ sheetName: null, address: { row: 1, column: 1 } })
  })

  it('parses Sheet1!A1', () => {
    const ref = parseSheetReference('Sheet1!A1')
    expect(ref).toEqual({ sheetName: 'Sheet1', address: { row: 0, column: 0 } })
  })

  it('parses quoted sheet name with apostrophe escape', () => {
    const ref = parseSheetReference("'Sheet ''Name'!A1:B2")
    expect(ref).toEqual({
      sheetName: "Sheet 'Name",
      range: { start: { row: 0, column: 0 }, end: { row: 1, column: 1 } },
    })
  })

  it('formats sheet references with quoting when needed', () => {
    expect(formatSheetReference('Sheet1', 'A1')).toBe('Sheet1!A1')
    expect(formatSheetReference('Sheet Name', 'A1')).toBe("'Sheet Name'!A1")
    expect(formatSheetReference("It's", 'A1')).toBe("'It''s'!A1")
    expect(formatSheetReference(null, 'A1')).toBe('A1')
  })
})
