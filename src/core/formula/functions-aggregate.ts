import type { CellValue } from '../workbook.js'
import { parseDecimalText } from '../coerce.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { expectArgs, numberOrNull, scalars } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/**
 * Aggregates. Numbers, booleans and numeric text count; blank and other
 * text are skipped; an error value anywhere propagates.
 */

function fnSum(args: ArgValue[]): CellValue {
  let sum = 0
  for (const arg of args) {
    for (const v of scalars(arg)) {
      const n = numberOrNull(v)
      if (n != null) sum += n
    }
  }
  return { kind: 'number', value: sum }
}

function fnAverage(args: ArgValue[]): CellValue {
  let sum = 0
  let count = 0
  for (const arg of args) {
    for (const v of scalars(arg)) {
      const n = numberOrNull(v)
      if (n != null) {
        sum += n
        count += 1
      }
    }
  }
  if (count === 0) throw new FormulaError('#DIV/0!', 'AVERAGE() over empty range')
  return { kind: 'number', value: sum / count }
}

function fnMin(args: ArgValue[]): CellValue {
  let min = Number.POSITIVE_INFINITY
  let count = 0
  for (const arg of args) {
    for (const v of scalars(arg)) {
      const n = numberOrNull(v)
      if (n != null) {
        if (n < min) min = n
        count += 1
      }
    }
  }
  if (count === 0) return { kind: 'number', value: 0 }
  return { kind: 'number', value: min }
}

function fnMax(args: ArgValue[]): CellValue {
  let max = Number.NEGATIVE_INFINITY
  let count = 0
  for (const arg of args) {
    for (const v of scalars(arg)) {
      const n = numberOrNull(v)
      if (n != null) {
        if (n > max) max = n
        count += 1
      }
    }
  }
  if (count === 0) return { kind: 'number', value: 0 }
  return { kind: 'number', value: max }
}

function fnCount(args: ArgValue[]): CellValue {
  let count = 0
  for (const arg of args) {
    for (const v of scalars(arg)) {
      if (v.kind === 'number' || (v.kind === 'string' && parseDecimalText(v.value) !== null)) count += 1
    }
  }
  return { kind: 'number', value: count }
}

function fnCountA(args: ArgValue[]): CellValue {
  let count = 0
  for (const arg of args) {
    for (const v of scalars(arg)) {
      if (v.kind !== 'blank') count += 1
    }
  }
  return { kind: 'number', value: count }
}

function fnCountBlank(args: ArgValue[]): CellValue {
  expectArgs('COUNTBLANK', args, 1)
  let count = 0
  for (const v of scalars(args[0])) {
    if (v.kind === 'blank' || (v.kind === 'string' && v.value === '')) count++
  }
  return { kind: 'number', value: count }
}

export const AGGREGATE_FUNCTIONS: Record<string, FunctionDefinition> = {
  SUM: { name: 'SUM', argMode: 'spreadRanges', impl: fnSum },
  AVERAGE: { name: 'AVERAGE', argMode: 'spreadRanges', impl: fnAverage },
  MIN: { name: 'MIN', argMode: 'spreadRanges', impl: fnMin },
  MAX: { name: 'MAX', argMode: 'spreadRanges', impl: fnMax },
  COUNT: { name: 'COUNT', argMode: 'spreadRanges', impl: fnCount },
  COUNTA: { name: 'COUNTA', argMode: 'spreadRanges', impl: fnCountA },
  COUNTBLANK: { name: 'COUNTBLANK', argMode: 'spreadRanges', impl: fnCountBlank },
}
