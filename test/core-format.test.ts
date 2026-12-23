/**
 * Format-string engine tests.
 *
 * Covers:
 * - Default / `general` / null format mirrors `deriveDisplayValue`
 * - Number formats: `0`, `0.00`, `#,##0`, `#,##0.00`
 * - Percent formats: `0%`, `0.00%`
 * - Currency formats: `$#,##0`, `$#,##0.00`
 * - Text passthrough (`@`, `text`)
 * - Date formats: `yyyy-mm-dd`, `dd/mm/yyyy`, `yyyy-mm-dd hh:mm:ss`
 * - Error cells always render their code regardless of format
 * - Blank cells always render null
 * - Edge cases: negative numbers, zero, non-finite, unsupported format
 * - `isSupportedFormat` rejects malformed strings
 */

import { describe, expect, it } from 'vitest'
import type { CellValue } from '../src/core/workbook.js'
import { formatCellValue, FORMAT_PRESETS, isSupportedFormat } from '../src/core/format.js'

const num = (v: number): CellValue => ({ kind: 'number', value: v })
const str = (v: string): CellValue => ({ kind: 'string', value: v })
const bool = (v: boolean): CellValue => ({ kind: 'boolean', value: v })
const blank: CellValue = { kind: 'blank' }
const err = (code: '#DIV/0!' | '#VALUE!' | '#REF!'): CellValue => ({ kind: 'error', code })

describe('formatCellValue — default / general', () => {
  it('null/empty/general format mirrors deriveDisplayValue', () => {
    expect(formatCellValue(num(42), null)).toBe('42')
    expect(formatCellValue(num(42), '')).toBe('42')
    expect(formatCellValue(num(42), 'general')).toBe('42')
    expect(formatCellValue(str('hi'), null)).toBe('hi')
    expect(formatCellValue(bool(true), null)).toBe('TRUE')
    expect(formatCellValue(bool(false), null)).toBe('FALSE')
  })

  it('blank cells always render null', () => {
    expect(formatCellValue(blank, null)).toBeNull()
    expect(formatCellValue(blank, '0.00')).toBeNull()
    expect(formatCellValue(blank, '$#,##0')).toBeNull()
    expect(formatCellValue(blank, 'yyyy-mm-dd')).toBeNull()
  })

  it('error cells always render their code regardless of format', () => {
    expect(formatCellValue(err('#DIV/0!'), null)).toBe('#DIV/0!')
    expect(formatCellValue(err('#DIV/0!'), '0.00')).toBe('#DIV/0!')
    expect(formatCellValue(err('#REF!'), '$#,##0.00')).toBe('#REF!')
    expect(formatCellValue(err('#VALUE!'), 'yyyy-mm-dd')).toBe('#VALUE!')
  })
})

describe('formatCellValue — integer + decimal', () => {
  it('rounds to integer with "0"', () => {
    expect(formatCellValue(num(42), '0')).toBe('42')
    expect(formatCellValue(num(42.7), '0')).toBe('43')
    expect(formatCellValue(num(-3.4), '0')).toBe('-3')
    expect(formatCellValue(num(0), '0')).toBe('0')
  })

  it('fixed-decimal with "0.00"', () => {
    expect(formatCellValue(num(42), '0.00')).toBe('42.00')
    expect(formatCellValue(num(3.14159), '0.00')).toBe('3.14')
    expect(formatCellValue(num(-3.14159), '0.00')).toBe('-3.14')
    expect(formatCellValue(num(0), '0.00')).toBe('0.00')
  })

  it('arbitrary decimal count derived from "0" count', () => {
    expect(formatCellValue(num(3.14159), '0.0000')).toBe('3.1416')
  })
})

describe('formatCellValue — thousands separator', () => {
  it('comma-separates integers with "#,##0"', () => {
    expect(formatCellValue(num(1234567), '#,##0')).toBe('1,234,567')
    expect(formatCellValue(num(1000), '#,##0')).toBe('1,000')
    expect(formatCellValue(num(999), '#,##0')).toBe('999')
    expect(formatCellValue(num(-1234), '#,##0')).toBe('-1,234')
  })

  it('thousands + decimals with "#,##0.00"', () => {
    expect(formatCellValue(num(1234567.89), '#,##0.00')).toBe('1,234,567.89')
    expect(formatCellValue(num(-1234.5), '#,##0.00')).toBe('-1,234.50')
  })
})

describe('formatCellValue — percent', () => {
  it('multiplies by 100 and appends % with "0%"', () => {
    expect(formatCellValue(num(0.5), '0%')).toBe('50%')
    expect(formatCellValue(num(0.123), '0%')).toBe('12%')
    expect(formatCellValue(num(1), '0%')).toBe('100%')
    expect(formatCellValue(num(0), '0%')).toBe('0%')
  })

  it('percent with decimals with "0.00%"', () => {
    expect(formatCellValue(num(0.5), '0.00%')).toBe('50.00%')
    expect(formatCellValue(num(0.12345), '0.00%')).toBe('12.35%')
  })
})

describe('formatCellValue — currency', () => {
  it('prepends $ with "$#,##0"', () => {
    expect(formatCellValue(num(1234), '$#,##0')).toBe('$1,234')
    expect(formatCellValue(num(0), '$#,##0')).toBe('$0')
    expect(formatCellValue(num(-1234), '$#,##0')).toBe('-$1,234')
  })

  it('currency with decimals with "$#,##0.00"', () => {
    expect(formatCellValue(num(1234.5), '$#,##0.00')).toBe('$1,234.50')
    expect(formatCellValue(num(-99.99), '$#,##0.00')).toBe('-$99.99')
  })
})

describe('formatCellValue — text passthrough', () => {
  it('@ format coerces every value to string', () => {
    expect(formatCellValue(num(42), '@')).toBe('42')
    expect(formatCellValue(str('hello'), '@')).toBe('hello')
    expect(formatCellValue(bool(true), '@')).toBe('TRUE')
  })

  it('"text" format alias works', () => {
    expect(formatCellValue(num(42), 'text')).toBe('42')
    expect(formatCellValue(str('hi'), 'TEXT')).toBe('hi')
  })
})

describe('formatCellValue — date', () => {
  it('renders ISO date string with "yyyy-mm-dd"', () => {
    expect(formatCellValue(str('2026-06-07'), 'yyyy-mm-dd')).toBe('2026-06-07')
    expect(formatCellValue(str('2026-06-07T12:34:56.000Z'), 'yyyy-mm-dd')).toBe('2026-06-07')
  })

  it('renders day/month/year with "dd/mm/yyyy"', () => {
    expect(formatCellValue(str('2026-06-07'), 'dd/mm/yyyy')).toBe('07/06/2026')
  })

  it('renders datetime with "yyyy-mm-dd hh:mm:ss"', () => {
    expect(formatCellValue(str('2026-06-07T12:34:56.000Z'), 'yyyy-mm-dd hh:mm:ss')).toBe('2026-06-07 12:34:56')
  })

  it('falls back to default rendering when string does not parse as a date', () => {
    expect(formatCellValue(str('not a date'), 'yyyy-mm-dd')).toBe('not a date')
  })
})

describe('formatCellValue — non-finite + non-numeric edges', () => {
  it('strings under number format render as the string itself', () => {
    expect(formatCellValue(str('hello'), '0.00')).toBe('hello')
  })

  it('booleans under number format render as TRUE/FALSE', () => {
    expect(formatCellValue(bool(true), '0.00')).toBe('TRUE')
    expect(formatCellValue(bool(false), '$#,##0')).toBe('FALSE')
  })
})

describe('FORMAT_PRESETS table', () => {
  it('every preset round-trips through formatCellValue for a representative number', () => {
    const v = num(1234.5)
    expect(formatCellValue(v, FORMAT_PRESETS.general)).toBe('1234.5')
    expect(formatCellValue(v, FORMAT_PRESETS.number)).toBe('1235')
    expect(formatCellValue(v, FORMAT_PRESETS['number-2dp'])).toBe('1234.50')
    expect(formatCellValue(v, FORMAT_PRESETS.thousands)).toBe('1,235')
    expect(formatCellValue(v, FORMAT_PRESETS['thousands-2dp'])).toBe('1,234.50')
    expect(formatCellValue(v, FORMAT_PRESETS.percent)).toBe('123450%')
    expect(formatCellValue(v, FORMAT_PRESETS['percent-2dp'])).toBe('123450.00%')
    expect(formatCellValue(v, FORMAT_PRESETS.currency)).toBe('$1,235')
    expect(formatCellValue(v, FORMAT_PRESETS['currency-2dp'])).toBe('$1,234.50')
    expect(formatCellValue(v, FORMAT_PRESETS.text)).toBe('1234.5')
  })
})

describe('isSupportedFormat', () => {
  it('accepts presets and null/general/empty', () => {
    expect(isSupportedFormat(null)).toBe(true)
    expect(isSupportedFormat('general')).toBe(true)
    expect(isSupportedFormat('')).toBe(true)
    expect(isSupportedFormat('0.00')).toBe(true)
    expect(isSupportedFormat('$#,##0.00')).toBe(true)
    expect(isSupportedFormat('yyyy-mm-dd')).toBe(true)
    expect(isSupportedFormat('@')).toBe(true)
  })

  it('rejects formats that have no digits/hashes/date tokens', () => {
    expect(isSupportedFormat('???')).toBe(false)
    expect(isSupportedFormat('foo bar')).toBe(false)
  })
})
