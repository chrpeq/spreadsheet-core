import type { CellValue } from '../workbook.js'
import { parseDecimalText } from '../coerce.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { isRangeArg } from './evaluator.js'

/**
 * Argument helpers shared by every function implementation.
 */

/** Flatten one argument (scalar, pre-flattened range or 2-D range) into scalars. */
export function scalars(arg: ArgValue): CellValue[] {
  if (isRangeArg(arg)) return arg.values.flat()
  return Array.isArray(arg) ? arg : [arg]
}

/** The first scalar of an argument; blank when the argument is empty. */
export function single(arg: ArgValue): CellValue {
  if (isRangeArg(arg)) return arg.values[0]?.[0] ?? { kind: 'blank' }
  if (Array.isArray(arg)) return arg.length > 0 ? arg[0] : { kind: 'blank' }
  return arg
}

/**
 * Numeric view of a scalar for aggregates: numbers and booleans count,
 * numeric text counts, blank and other text are skipped (`null`), and an
 * error value propagates by throwing.
 */
export function numberOrNull(value: CellValue): number | null {
  switch (value.kind) {
    case 'number':
      return value.value
    case 'boolean':
      return value.value ? 1 : 0
    case 'blank':
      return null
    case 'string':
      return parseDecimalText(value.value)
    case 'error':
      throw new FormulaError(value.code, value.detail)
  }
}

/** Every numeric value across the arguments, in argument order. */
export function numbersIn(args: ArgValue[]): number[] {
  const out: number[] = []
  for (const arg of args) {
    for (const v of scalars(arg)) {
      const n = numberOrNull(v)
      if (n !== null) out.push(n)
    }
  }
  return out
}

/**
 * Flag argument (VLOOKUP range_lookup, RANK order, TEXTJOIN ignore_empty):
 * TRUE, a non-zero number, or the text "TRUE"/"1".
 */
export function truthy(value: CellValue): boolean {
  switch (value.kind) {
    case 'boolean':
      return value.value
    case 'number':
      return value.value !== 0
    case 'string':
      return value.value.toLowerCase() === 'true' || value.value === '1'
    case 'blank':
      return false
    case 'error':
      throw new FormulaError(value.code, value.detail)
  }
}

export function expectArgs(name: string, args: ArgValue[], min: number, max = min): void {
  if (args.length < min || args.length > max) {
    const range = min === max ? String(min) : `${min}–${max}`
    throw new FormulaError('#VALUE!', `${name} expects ${range} argument${max > 1 ? 's' : ''}, got ${args.length}`)
  }
}

/**
 * Rounding. Scaled values are first trimmed to 15 significant digits, which
 * is the precision a spreadsheet shows and rounds at: `1.005 * 100` is
 * `100.49999999999999` in binary floating point, and Excel rounds it to 101.
 */
function toSpreadsheetPrecision(n: number): number {
  return Number.isFinite(n) ? Number(n.toPrecision(15)) : n
}

function scaleAndRound(x: number, digits: number, roundFn: (n: number) => number): number {
  const magnitude = Math.abs(x)
  let rounded: number
  if (digits >= 0) {
    const factor = 10 ** digits
    rounded = roundFn(toSpreadsheetPrecision(magnitude * factor)) / factor
  } else {
    const divisor = 10 ** -digits
    rounded = roundFn(toSpreadsheetPrecision(magnitude / divisor)) * divisor
  }
  const signed = Math.sign(x) * rounded
  return signed === 0 ? 0 : signed
}

/** Excel ROUND: halves round away from zero (`ROUND(-2.5, 0)` is -3). */
export function roundHalfAwayFromZero(x: number, digits: number): number {
  return scaleAndRound(x, digits, Math.round)
}

/** Excel ROUNDUP / ROUNDDOWN: away from zero / toward zero. */
export function roundDirected(x: number, digits: number, direction: 'up' | 'down'): number {
  return scaleAndRound(x, digits, direction === 'up' ? Math.ceil : Math.floor)
}
