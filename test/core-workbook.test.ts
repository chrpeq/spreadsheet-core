import { describe, expect, it } from 'vitest'
import {
  cellAddressFromKey,
  cellKey,
  clearCell,
  createBlankCell,
  createEmptySheetSizing,
  createWorkbook,
  deriveDisplayValue,
  findSheetByName,
  getCell,
  getSheet,
  nextSheetIndex,
  reindexSheets,
  setCell,
  WorkbookError,
} from '../src/core/workbook.js'

const NOW = '2026-06-06T12:00:00.000Z'

describe('workbook: creation + sheet access', () => {
  it('creates a workbook with one default sheet', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    expect(wb.sheets).toHaveLength(1)
    expect(wb.sheets[0]).toMatchObject({ id: 'sh1', name: 'Sheet1', index: 0 })
    expect(wb.currentSequence).toBe(0)
    expect(wb.formatVersion).toBe('0.1.0')
  })

  it('respects initialSheetName when supplied', () => {
    const wb = createWorkbook({
      id: 'wb1',
      name: 'Demo',
      createdAt: NOW,
      initialSheetId: 'sh1',
      initialSheetName: 'Data',
    })
    expect(wb.sheets[0].name).toBe('Data')
  })

  it('getSheet throws on missing id', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    expect(() => getSheet(wb, 'missing')).toThrow(WorkbookError)
  })

  it('findSheetByName returns null when not found', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    expect(findSheetByName(wb, 'Sheet1')).not.toBeNull()
    expect(findSheetByName(wb, 'Nope')).toBeNull()
  })
})

describe('workbook: cell get/set/clear', () => {
  it('setCell + getCell round-trip', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    const sheet = wb.sheets[0]
    const cell = {
      ...createBlankCell(NOW),
      rawValue: '42',
      computedValue: { kind: 'number' as const, value: 42 },
      valueType: 'number' as const,
      displayValue: '42',
    }
    setCell(sheet, { row: 0, column: 0 }, cell)
    expect(getCell(sheet, { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 42 })
  })

  it('clearCell removes the entry', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    const sheet = wb.sheets[0]
    setCell(sheet, { row: 0, column: 0 }, createBlankCell(NOW))
    expect(getCell(sheet, { row: 0, column: 0 })).not.toBeNull()
    clearCell(sheet, { row: 0, column: 0 })
    expect(getCell(sheet, { row: 0, column: 0 })).toBeNull()
  })

  it('cellKey + cellAddressFromKey round-trip', () => {
    const key = cellKey({ row: 9, column: 26 })
    expect(key).toBe('9:26')
    expect(cellAddressFromKey(key)).toEqual({ row: 9, column: 26 })
  })
})

describe('workbook: deriveDisplayValue', () => {
  it('blank -> null', () => {
    expect(deriveDisplayValue({ kind: 'blank' })).toBeNull()
  })

  it('numeric -> string', () => {
    expect(deriveDisplayValue({ kind: 'number', value: 42 })).toBe('42')
    expect(deriveDisplayValue({ kind: 'number', value: 1.5 })).toBe('1.5')
  })

  it('boolean -> TRUE / FALSE', () => {
    expect(deriveDisplayValue({ kind: 'boolean', value: true })).toBe('TRUE')
    expect(deriveDisplayValue({ kind: 'boolean', value: false })).toBe('FALSE')
  })

  it('error -> error code', () => {
    expect(deriveDisplayValue({ kind: 'error', code: '#DIV/0!' })).toBe('#DIV/0!')
  })

  it('non-finite number -> null', () => {
    expect(deriveDisplayValue({ kind: 'number', value: Number.POSITIVE_INFINITY })).toBeNull()
    expect(deriveDisplayValue({ kind: 'number', value: Number.NaN })).toBeNull()
  })
})

describe('workbook: sheet index management', () => {
  it('nextSheetIndex returns 0 for empty list and max+1 otherwise', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    expect(nextSheetIndex(wb)).toBe(1)
  })

  it('reindexSheets renumbers from 0', () => {
    const wb = createWorkbook({ id: 'wb1', name: 'Demo', createdAt: NOW, initialSheetId: 'sh1' })
    wb.sheets.push({
      id: 'sh2',
      name: 'Sheet2',
      index: 7,
      rowCount: 1000,
      columnCount: 50,
      ...createEmptySheetSizing(),
      cells: new Map(),
      protectedRanges: [],
    })
    wb.sheets.push({
      id: 'sh3',
      name: 'Sheet3',
      index: 3,
      rowCount: 1000,
      columnCount: 50,
      ...createEmptySheetSizing(),
      cells: new Map(),
      protectedRanges: [],
    })
    reindexSheets(wb)
    const indexed = wb.sheets.slice().sort((a, b) => a.index - b.index)
    expect(indexed.map((s) => s.id)).toEqual(['sh1', 'sh3', 'sh2'])
    expect(indexed.map((s) => s.index)).toEqual([0, 1, 2])
  })
})
