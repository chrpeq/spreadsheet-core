/**
 * Extended function registry tests. At least one assertion per function,
 * plus
 * coercion/error semantics on the high-risk groups (criteria, lookups,
 * dates, financial convergence).
 */

import { describe, expect, it } from 'vitest'
import { parse } from '../src/core/formula/parser.js'
import { evaluate } from '../src/core/formula/evaluator.js'
import { FUNCTION_NAMES, FUNCTION_REGISTRY } from '../src/core/formula/functions.js'
import type { CellValue } from '../src/core/workbook.js'

type GridCell = [number, number, CellValue]

function makeContext(cells: GridCell[]) {
  const map = new Map<string, CellValue>()
  for (const [row, col, value] of cells) map.set(`${row}:${col}`, value)
  return {
    getCellValue: (_sheet: string | null, row: number, column: number): CellValue =>
      map.get(`${row}:${column}`) ?? { kind: 'blank' },
    now: () => new Date('2026-06-12T12:00:00.000Z'),
  }
}

function evalExpr(input: string, cells: GridCell[] = []): CellValue {
  return evaluate(parse(input), makeContext(cells))
}

function num(value: number): CellValue {
  return { kind: 'number', value }
}

function str(value: string): CellValue {
  return { kind: 'string', value }
}

function bool(value: boolean): CellValue {
  return { kind: 'boolean', value }
}

// A1:A5 = 10, 20, 30, 40, 50 · B1:B5 = apple, banana, apple, cherry, apple
const GRID: GridCell[] = [
  [0, 0, num(10)],
  [1, 0, num(20)],
  [2, 0, num(30)],
  [3, 0, num(40)],
  [4, 0, num(50)],
  [0, 1, str('apple')],
  [1, 1, str('banana')],
  [2, 1, str('apple')],
  [3, 1, str('cherry')],
  [4, 1, str('apple')],
]

describe('registry composition', () => {
  it('holds exactly the 87 documented functions, names unique', () => {
    expect(FUNCTION_NAMES).toHaveLength(87)
    expect(new Set(FUNCTION_NAMES).size).toBe(87)
    expect(Object.keys(FUNCTION_REGISTRY)).toEqual(FUNCTION_NAMES)
  })
})

/**
 * One evaluated call per registered function. The table's keys must equal
 * FUNCTION_NAMES, so adding a function without a test here fails the suite.
 * A number expectation with a precision is compared with toBeCloseTo.
 */
const EVERY_FUNCTION: Record<string, [formula: string, expected: CellValue, digits?: number]> = {
  SUM: ['SUM(A1:A5)', num(150)],
  AVERAGE: ['AVERAGE(A1:A5)', num(30)],
  MIN: ['MIN(A1:A5)', num(10)],
  MAX: ['MAX(A1:A5)', num(50)],
  COUNT: ['COUNT(A1:B5)', num(5)],
  COUNTA: ['COUNTA(A1:B5)', num(10)],
  COUNTBLANK: ['COUNTBLANK(C1:C2)', num(2)],
  SUMIF: ['SUMIF(A1:A5, ">25")', num(120)],
  SUMIFS: ['SUMIFS(A1:A5, B1:B5, "apple", A1:A5, ">15")', num(80)],
  COUNTIF: ['COUNTIF(B1:B5, "apple")', num(3)],
  COUNTIFS: ['COUNTIFS(B1:B5, "apple", A1:A5, ">15")', num(2)],
  AVERAGEIF: ['AVERAGEIF(B1:B5, "apple", A1:A5)', num(30)],
  AVERAGEIFS: ['AVERAGEIFS(A1:A5, B1:B5, "apple", A1:A5, ">15")', num(40)],
  IF: ['IF(A1 > 5, "y", "n")', str('y')],
  AND: ['AND(TRUE, A1 > 5)', bool(true)],
  OR: ['OR(FALSE, A1 > 50)', bool(false)],
  NOT: ['NOT(FALSE)', bool(true)],
  IFERROR: ['IFERROR(1/0, "div")', str('div')],
  VLOOKUP: ['VLOOKUP(30, A1:B5, 2, FALSE)', str('apple')],
  XLOOKUP: ['XLOOKUP("banana", B1:B5, A1:A5)', num(20)],
  INDEX: ['INDEX(A1:B5, 2, 2)', str('banana')],
  MATCH: ['MATCH(35, A1:A5)', num(3)],
  LEN: ['LEN("abc")', num(3)],
  CONCAT: ['CONCAT("a", 1, TRUE)', str('a1TRUE')],
  TEXTJOIN: ['TEXTJOIN("-", TRUE, "a", "", "b")', str('a-b')],
  TEXT: ['TEXT(0.125, "0.00%")', str('12.50%')],
  LEFT: ['LEFT("DataSet", 4)', str('Data')],
  RIGHT: ['RIGHT("DataSet", 3)', str('Set')],
  MID: ['MID("DataSet", 5, 3)', str('Set')],
  TRIM: ['TRIM("  a   b  ")', str('a b')],
  UPPER: ['UPPER("abc")', str('ABC')],
  LOWER: ['LOWER("ABC")', str('abc')],
  PROPER: ['PROPER("unit price list")', str('Unit Price List')],
  SUBSTITUTE: ['SUBSTITUTE("a-b-c", "-", "+")', str('a+b+c')],
  REPLACE: ['REPLACE("abcdef", 2, 3, "XY")', str('aXYef')],
  FIND: ['FIND("Set", "DataSet")', num(5)],
  SEARCH: ['SEARCH("set", "DataSet")', num(5)],
  REPT: ['REPT("ab", 3)', str('ababab')],
  VALUE: ['VALUE("42.5")', num(42.5)],
  TODAY: ['TODAY()', str('2026-06-12')],
  NOW: ['NOW()', str('2026-06-12T12:00:00.000Z')],
  DATE: ['DATE(2026, 2, 30)', str('2026-03-02')],
  YEAR: ['YEAR("2026-06-12")', num(2026)],
  MONTH: ['MONTH("2026-06-12")', num(6)],
  DAY: ['DAY("2026-06-12")', num(12)],
  EOMONTH: ['EOMONTH("2026-01-15", 1)', str('2026-02-28')],
  WEEKDAY: ['WEEKDAY("2026-06-12")', num(6)],
  WEEKNUM: ['WEEKNUM("2026-01-08")', num(2)],
  NETWORKDAYS: ['NETWORKDAYS("2026-06-08", "2026-06-12")', num(5)],
  WORKDAY: ['WORKDAY("2026-06-12", 1)', str('2026-06-15')],
  DAYS: ['DAYS("2026-06-12", "2026-06-01")', num(11)],
  DATEDIF: ['DATEDIF("2026-01-01", "2026-06-12", "M")', num(5)],
  ABS: ['ABS(-3)', num(3)],
  ROUND: ['ROUND(-2.5, 0)', num(-3)],
  ROUNDUP: ['ROUNDUP(1.21, 1)', num(1.3)],
  ROUNDDOWN: ['ROUNDDOWN(1.29, 1)', num(1.2)],
  MOD: ['MOD(-7, 3)', num(2)],
  POWER: ['POWER(2, 10)', num(1024)],
  SQRT: ['SQRT(16)', num(4)],
  CEILING: ['CEILING(4.2, 1)', num(5)],
  FLOOR: ['FLOOR(4.8, 1)', num(4)],
  INT: ['INT(-1.5)', num(-2)],
  TRUNC: ['TRUNC(-1.5)', num(-1)],
  SIGN: ['SIGN(-5)', num(-1)],
  EXP: ['EXP(1)', num(Math.E), 12],
  LN: ['LN(1)', num(0)],
  LOG: ['LOG(8, 2)', num(3), 12],
  LOG10: ['LOG10(1000)', num(3)],
  PI: ['PI()', num(Math.PI)],
  MEDIAN: ['MEDIAN(A1:A5)', num(30)],
  MODE: ['MODE(1, 2, 2, 3)', num(2)],
  STDEV: ['STDEV(2, 4, 4, 4, 5, 5, 7, 9)', num(Math.sqrt(32 / 7)), 12],
  'STDEV.P': ['STDEV.P(2, 4, 4, 4, 5, 5, 7, 9)', num(2)],
  STDEVP: ['STDEVP(2, 4, 4, 4, 5, 5, 7, 9)', num(2)],
  VAR: ['VAR(1, 2, 3, 4)', num(5 / 3), 12],
  'VAR.P': ['VAR.P(1, 2, 3, 4)', num(1.25)],
  VARP: ['VARP(1, 2, 3, 4)', num(1.25)],
  PERCENTILE: ['PERCENTILE(A1:A5, 0.5)', num(30)],
  RANK: ['RANK(30, A1:A5)', num(3)],
  LARGE: ['LARGE(A1:A5, 2)', num(40)],
  SMALL: ['SMALL(A1:A5, 2)', num(20)],
  PMT: ['PMT(0, 10, 1000)', num(-100)],
  FV: ['FV(0, 10, -100)', num(1000)],
  PV: ['PV(0, 10, -100)', num(1000)],
  NPV: ['NPV(0.1, 110)', num(100), 9],
  IRR: ['IRR(A6:A7)', num(0.1), 9],
  RATE: ['RATE(1, 0, -100, 110)', num(0.1), 9],
}

describe('every registered function evaluates', () => {
  it('has one case per registered function', () => {
    expect(Object.keys(EVERY_FUNCTION).sort()).toEqual([...FUNCTION_NAMES].sort())
  })

  // A6:A7 = -100, 110 (cash flows for IRR).
  const grid: GridCell[] = [...GRID, [5, 0, num(-100)], [6, 0, num(110)]]
  it.each(Object.entries(EVERY_FUNCTION))('%s', (_name, [formula, expected, digits]) => {
    const result = evalExpr(formula, grid)
    if (digits !== undefined && expected.kind === 'number') {
      expect(result.kind).toBe('number')
      expect((result as { value: number }).value).toBeCloseTo(expected.value, digits)
    } else {
      expect(result).toEqual(expected)
    }
  })
})

describe('conditional aggregates', () => {
  it('SUMIF with comparison criterion', () => {
    expect(evalExpr('SUMIF(A1:A5, ">25")', GRID)).toEqual(num(120))
  })
  it('SUMIF with separate sum range + text criterion', () => {
    expect(evalExpr('SUMIF(B1:B5, "apple", A1:A5)', GRID)).toEqual(num(90))
  })
  it('SUMIF wildcard criterion', () => {
    expect(evalExpr('SUMIF(B1:B5, "a*", A1:A5)', GRID)).toEqual(num(90))
  })
  it('SUMIFS with two criteria', () => {
    expect(evalExpr('SUMIFS(A1:A5, B1:B5, "apple", A1:A5, ">15")', GRID)).toEqual(num(80))
  })
  it('COUNTIF / COUNTIFS / COUNTBLANK', () => {
    expect(evalExpr('COUNTIF(B1:B5, "apple")', GRID)).toEqual(num(3))
    expect(evalExpr('COUNTIFS(B1:B5, "apple", A1:A5, ">15")', GRID)).toEqual(num(2))
    expect(evalExpr('COUNTBLANK(A1:A6)', GRID)).toEqual(num(1))
  })
  it('AVERAGEIF / AVERAGEIFS, and #DIV/0! on no match', () => {
    expect(evalExpr('AVERAGEIF(B1:B5, "apple", A1:A5)', GRID)).toEqual(num(30))
    expect(evalExpr('AVERAGEIFS(A1:A5, B1:B5, "apple")', GRID)).toEqual(num(30))
    expect(evalExpr('AVERAGEIF(B1:B5, "mango", A1:A5)', GRID)).toMatchObject({ kind: 'error', code: '#DIV/0!' })
  })
  it('mismatched range sizes error', () => {
    expect(evalExpr('SUMIF(B1:B5, "apple", A1:A3)', GRID)).toMatchObject({ kind: 'error', code: '#VALUE!' })
  })
})

describe('IFERROR + lookups', () => {
  it('IFERROR passes values through and catches errors (including thrown ones)', () => {
    expect(evalExpr('IFERROR(42, "fallback")')).toEqual(num(42))
    expect(evalExpr('IFERROR(1/0, "fallback")')).toEqual(str('fallback'))
  })
  it('VLOOKUP exact match returns the requested column', () => {
    expect(evalExpr('VLOOKUP("banana", B1:B5, 1, FALSE)', GRID)).toEqual(str('banana'))
    const grid2: GridCell[] = [...GRID, [0, 2, num(1)], [1, 2, num(2)], [2, 2, num(3)], [3, 2, num(4)], [4, 2, num(5)]]
    expect(evalExpr('VLOOKUP("cherry", B1:C5, 2, FALSE)', grid2)).toEqual(num(4))
  })
  it('VLOOKUP errors: #N/A on no match, #REF! on bad column', () => {
    expect(evalExpr('VLOOKUP("mango", B1:B5, 1, FALSE)', GRID)).toMatchObject({ kind: 'error', code: '#N/A' })
    expect(evalExpr('VLOOKUP("apple", B1:B5, 9, FALSE)', GRID)).toMatchObject({ kind: 'error', code: '#REF!' })
  })
  it('XLOOKUP exact match with not-found default', () => {
    expect(evalExpr('XLOOKUP("banana", B1:B5, A1:A5)', GRID)).toEqual(num(20))
    expect(evalExpr('XLOOKUP("mango", B1:B5, A1:A5, "none")', GRID)).toEqual(str('none'))
  })
  it('INDEX + MATCH compose', () => {
    expect(evalExpr('INDEX(A1:A5, 3)', GRID)).toEqual(num(30))
    expect(evalExpr('MATCH("cherry", B1:B5, 0)', GRID)).toEqual(num(4))
    expect(evalExpr('INDEX(A1:A5, MATCH("cherry", B1:B5, 0))', GRID)).toEqual(num(40))
  })
})

describe('text functions', () => {
  it.each([
    ['LEFT("DataSet", 4)', str('Data')],
    ['RIGHT("DataSet", 3)', str('Set')],
    ['MID("DataSet", 5, 3)', str('Set')],
    ['TRIM("  a   b  ")', str('a b')],
    ['UPPER("abc")', str('ABC')],
    ['LOWER("ABC")', str('abc')],
    ['PROPER("unit price list")', str('Unit Price List')],
    ['SUBSTITUTE("a-b-c", "-", "+")', str('a+b+c')],
    ['SUBSTITUTE("a-b-c", "-", "+", 2)', str('a-b+c')],
    ['REPLACE("abcdef", 2, 3, "XY")', str('aXYef')],
    ['FIND("Set", "DataSet")', num(5)],
    ['SEARCH("set", "DataSet")', num(5)],
    ['REPT("ab", 3)', str('ababab')],
    ['VALUE("42.5")', num(42.5)],
    ['TEXTJOIN("-", TRUE, "a", "", "b")', str('a-b')],
    ['TEXT(0.125, "0.00%")', str('12.50%')],
  ])('%s', (expr, expected) => {
    expect(evalExpr(expr)).toEqual(expected)
  })
  it('FIND is case-sensitive (errors), SEARCH is not', () => {
    expect(evalExpr('FIND("set", "DataSet")')).toMatchObject({ kind: 'error', code: '#VALUE!' })
  })
})

describe('date functions (ISO string convention)', () => {
  it.each([
    ['DATE(2026, 6, 12)', str('2026-06-12')],
    ['YEAR("2026-06-12")', num(2026)],
    ['MONTH("2026-06-12")', num(6)],
    ['DAY("2026-06-12")', num(12)],
    ['EOMONTH("2026-06-12", 0)', str('2026-06-30')],
    ['EOMONTH("2026-01-15", 1)', str('2026-02-28')],
    ['WEEKDAY("2026-06-12")', num(6)], // Friday, type 1 (Sun=1)
    ['WEEKDAY("2026-06-12", 2)', num(5)], // Friday, type 2 (Mon=1)
    ['DAYS("2026-06-12", "2026-06-01")', num(11)],
    ['DATEDIF("2024-06-12", "2026-06-11", "Y")', num(1)],
    ['DATEDIF("2026-01-01", "2026-06-12", "M")', num(5)],
  ])('%s', (expr, expected) => {
    expect(evalExpr(expr)).toEqual(expected)
  })
  it('NETWORKDAYS counts weekdays inclusive, minus holidays', () => {
    // Mon 2026-06-08 .. Fri 2026-06-12 = 5 weekdays
    expect(evalExpr('NETWORKDAYS("2026-06-08", "2026-06-12")')).toEqual(num(5))
    expect(evalExpr('NETWORKDAYS("2026-06-08", "2026-06-12", "2026-06-10")')).toEqual(num(4))
  })
  it('WORKDAY skips weekends', () => {
    // Fri + 1 workday = Monday
    expect(evalExpr('WORKDAY("2026-06-12", 1)')).toEqual(str('2026-06-15'))
  })
  it('WEEKNUM returns a plausible week number', () => {
    const result = evalExpr('WEEKNUM("2026-06-12")')
    expect(result.kind).toBe('number')
    expect((result as { value: number }).value).toBeGreaterThanOrEqual(23)
    expect((result as { value: number }).value).toBeLessThanOrEqual(25)
  })
  it('invalid date strings error with #VALUE!', () => {
    expect(evalExpr('YEAR("not a date")')).toMatchObject({ kind: 'error', code: '#VALUE!' })
  })
})

describe('math functions', () => {
  it.each([
    ['MOD(10, 3)', num(1)],
    ['MOD(-1, 3)', num(2)], // Excel sign-of-divisor semantics
    ['POWER(2, 10)', num(1024)],
    ['SQRT(144)', num(12)],
    ['CEILING(4.2)', num(5)],
    ['CEILING(4.2, 0.5)', num(4.5)],
    ['FLOOR(4.8)', num(4)],
    ['INT(4.9)', num(4)],
    ['INT(-4.1)', num(-5)],
    ['TRUNC(-4.9)', num(-4)],
    ['ROUNDUP(4.21, 1)', num(4.3)],
    ['ROUNDDOWN(4.29, 1)', num(4.2)],
    ['SIGN(-7)', num(-1)],
    ['LOG(100)', num(2)],
    ['LOG(8, 2)', num(3)],
    ['LOG10(1000)', num(3)],
  ])('%s', (expr, expected) => {
    const result = evalExpr(expr)
    expect(result.kind).toBe('number')
    expect((result as { value: number }).value).toBeCloseTo((expected as { value: number }).value, 9)
  })
  it('EXP/LN round-trip and PI', () => {
    const e = evalExpr('LN(EXP(1))')
    expect((e as { value: number }).value).toBeCloseTo(1, 9)
    expect((evalExpr('PI()') as { value: number }).value).toBeCloseTo(Math.PI, 9)
  })
  it('MOD by zero and SQRT of negative error', () => {
    expect(evalExpr('MOD(5, 0)')).toMatchObject({ kind: 'error', code: '#DIV/0!' })
    expect(evalExpr('SQRT(-1)')).toMatchObject({ kind: 'error', code: '#NUM!' })
  })
})

describe('statistical functions', () => {
  it.each([
    ['MEDIAN(A1:A5)', 30],
    ['MEDIAN(A1:A4)', 25],
    ['STDEV(A1:A5)', Math.sqrt(250)],
    ['STDEV.P(A1:A5)', Math.sqrt(200)],
    ['STDEVP(A1:A5)', Math.sqrt(200)],
    ['VAR(A1:A5)', 250],
    ['VAR.P(A1:A5)', 200],
    ['PERCENTILE(A1:A5, 0.5)', 30],
    ['PERCENTILE(A1:A5, 0.25)', 20],
    ['RANK(40, A1:A5)', 2],
    ['LARGE(A1:A5, 2)', 40],
    ['SMALL(A1:A5, 2)', 20],
  ])('%s', (expr, expected) => {
    const result = evalExpr(expr, GRID)
    expect(result.kind).toBe('number')
    expect((result as { value: number }).value).toBeCloseTo(expected as number, 9)
  })
  it('MODE returns the most frequent value, #N/A when all unique', () => {
    const grid: GridCell[] = [
      [0, 0, num(7)],
      [1, 0, num(7)],
      [2, 0, num(3)],
    ]
    expect(evalExpr('MODE(A1:A3)', grid)).toEqual(num(7))
    expect(evalExpr('MODE(A1:A5)', GRID)).toMatchObject({ kind: 'error', code: '#N/A' })
  })
})

describe('financial functions', () => {
  it('PMT matches the standard annuity formula', () => {
    // $100k over 240 months at 0.5%/month ≈ -716.43
    const result = evalExpr('PMT(0.005, 240, 100000)')
    expect((result as { value: number }).value).toBeCloseTo(-716.43, 1)
  })
  it('PMT zero-rate degenerate case', () => {
    expect(evalExpr('PMT(0, 10, 1000)')).toEqual(num(-100))
  })
  it('FV / PV are inverses around the same cash flow', () => {
    const fv = evalExpr('FV(0.01, 12, -100)')
    expect((fv as { value: number }).value).toBeCloseTo(1268.25, 1)
    const pv = evalExpr('PV(0.01, 12, -100)')
    expect((pv as { value: number }).value).toBeCloseTo(1125.51, 1)
  })
  it('NPV discounts from period 1', () => {
    const result = evalExpr('NPV(0.1, 100, 100)')
    expect((result as { value: number }).value).toBeCloseTo(100 / 1.1 + 100 / 1.21, 6)
  })
  it('IRR solves the canonical example and errors without sign change', () => {
    const grid: GridCell[] = [
      [0, 0, num(-1000)],
      [1, 0, num(500)],
      [2, 0, num(500)],
      [3, 0, num(500)],
    ]
    const result = evalExpr('IRR(A1:A4)', grid)
    expect((result as { value: number }).value).toBeCloseTo(0.2337, 3)
    const allPos: GridCell[] = [
      [0, 0, num(100)],
      [1, 0, num(100)],
    ]
    expect(evalExpr('IRR(A1:A2)', allPos)).toMatchObject({ kind: 'error', code: '#NUM!' })
  })
  it('RATE recovers the rate PMT was computed at', () => {
    const result = evalExpr('RATE(240, -716.431, 100000)')
    expect((result as { value: number }).value).toBeCloseTo(0.005, 4)
  })
})

describe('MATCH approximate modes', () => {
  // D1:D4 descending 10, 8, 6, 4 · A1:A5 ascending 10..50
  const grid: GridCell[] = [...GRID, [0, 3, num(10)], [1, 3, num(8)], [2, 3, num(6)], [3, 3, num(4)]]
  it.each([
    ['MATCH(35, A1:A5, 1)', num(3)],
    ['MATCH(50, A1:A5, 1)', num(5)],
    ['MATCH(7, D1:D4, -1)', num(2)],
    ['MATCH(8, D1:D4, -1)', num(2)],
    ['MATCH(4, D1:D4, -1)', num(4)],
    ['MATCH(10, D1:D4, -1)', num(1)],
  ])('%s', (expr, expected) => {
    expect(evalExpr(expr, grid)).toEqual(expected)
  })
  it('returns #N/A when nothing qualifies', () => {
    expect(evalExpr('MATCH(5, A1:A5, 1)', grid)).toMatchObject({ kind: 'error', code: '#N/A' })
    expect(evalExpr('MATCH(11, D1:D4, -1)', grid)).toMatchObject({ kind: 'error', code: '#N/A' })
  })
})

describe('rounding is decimal and half away from zero', () => {
  it.each([
    ['ROUND(2.5, 0)', 3],
    ['ROUND(-2.5, 0)', -3],
    ['ROUND(1.005, 2)', 1.01],
    ['ROUND(-1.005, 2)', -1.01],
    ['ROUND(1234.5678, -2)', 1200],
    ['ROUND(0.1 + 0.2, 15)', 0.3],
    ['ROUNDUP(-1.21, 1)', -1.3],
    ['ROUNDDOWN(-1.29, 1)', -1.2],
    ['ROUNDUP(0.1 + 0.2, 1)', 0.3],
  ])('%s = %d', (expr, expected) => {
    expect(evalExpr(expr)).toEqual(num(expected))
  })
})

describe('text to number coercion follows spreadsheet rules, not JavaScript Number()', () => {
  it.each(['"0x10"+0', '"1_000"+0', '"Infinity"+0', '"0b11"+0', '""+0'])('%s is #VALUE!', (expr) => {
    expect(evalExpr(expr)).toMatchObject({ kind: 'error', code: '#VALUE!' })
  })
  it.each([
    ['"  12  "+0', 12],
    ['"1.5e3"+0', 1500],
    ['"-.5"+0', -0.5],
  ])('%s', (expr, expected) => {
    expect(evalExpr(expr)).toEqual(num(expected))
  })
  it('aggregates and criteria skip hex text instead of reading it as a number', () => {
    const grid: GridCell[] = [
      [0, 0, str('0x10')],
      [1, 0, num(5)],
    ]
    expect(evalExpr('SUM(A1:A2)', grid)).toEqual(num(5))
    expect(evalExpr('COUNT(A1:A2)', grid)).toEqual(num(1))
    expect(evalExpr('COUNTIF(A1:A2, ">1")', grid)).toEqual(num(1))
  })
})

describe('evaluation does not depend on the host', () => {
  it('reads zone-less date-times as UTC', () => {
    expect(evalExpr('YEAR("2026-01-01T00:00:00")')).toEqual(num(2026))
    expect(evalExpr('DAY("2026-01-01 23:30")')).toEqual(num(1))
    expect(evalExpr('YEAR("2025-12-31T23:30:00-05:00")')).toEqual(num(2026))
  })
  it('rejects date text outside the ISO forms instead of guessing with the host parser', () => {
    expect(evalExpr('YEAR("Jan 1 2026")')).toMatchObject({ kind: 'error', code: '#VALUE!' })
    expect(evalExpr('YEAR("01/02/2026")')).toMatchObject({ kind: 'error', code: '#VALUE!' })
  })
  it('compares strings case-insensitively by code point', () => {
    expect(evalExpr('"a" < "B"')).toEqual(bool(true))
    expect(evalExpr('"apple" = "APPLE"')).toEqual(bool(true))
    expect(evalExpr('"Z" < "a"')).toEqual(bool(false))
    expect(evalExpr('"é" > "f"')).toEqual(bool(true))
  })
})

describe('numeric results are always finite', () => {
  it.each(['2^1024', '1E308*10', '(-8)^(1/3)', '-1E308-1E308', '1E308/1E-10', 'EXP(1000)'])('%s is #NUM!', (expr) => {
    expect(evalExpr(expr)).toMatchObject({ kind: 'error', code: '#NUM!' })
  })
})
