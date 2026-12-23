import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { coerceBoolean } from './evaluator.js'
import { scalars, single } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/** Logical functions. IFERROR, which needs lazy evaluation, lives with the lookups. */

function fnIf(args: ArgValue[]): CellValue {
  if (args.length < 2 || args.length > 3) {
    throw new FormulaError('#VALUE!', `IF expects 2 or 3 arguments, got ${args.length}`)
  }
  const cond = single(args[0])
  const truthy = coerceBoolean(cond)
  if (truthy) return single(args[1])
  return args.length === 3 ? single(args[2]) : { kind: 'boolean', value: false }
}

function fnAnd(args: ArgValue[]): CellValue {
  if (args.length === 0) throw new FormulaError('#VALUE!', 'AND expects at least 1 argument')
  for (const arg of args) {
    for (const v of scalars(arg)) {
      if (v.kind === 'blank') continue
      if (!coerceBoolean(v)) return { kind: 'boolean', value: false }
    }
  }
  return { kind: 'boolean', value: true }
}

function fnOr(args: ArgValue[]): CellValue {
  if (args.length === 0) throw new FormulaError('#VALUE!', 'OR expects at least 1 argument')
  for (const arg of args) {
    for (const v of scalars(arg)) {
      if (v.kind === 'blank') continue
      if (coerceBoolean(v)) return { kind: 'boolean', value: true }
    }
  }
  return { kind: 'boolean', value: false }
}

function fnNot(args: ArgValue[]): CellValue {
  if (args.length !== 1) throw new FormulaError('#VALUE!', `NOT expects 1 argument, got ${args.length}`)
  return { kind: 'boolean', value: !coerceBoolean(single(args[0])) }
}

export const LOGICAL_FUNCTIONS: Record<string, FunctionDefinition> = {
  IF: { name: 'IF', argMode: 'eager', impl: fnIf },
  AND: { name: 'AND', argMode: 'spreadRanges', impl: fnAnd },
  OR: { name: 'OR', argMode: 'spreadRanges', impl: fnOr },
  NOT: { name: 'NOT', argMode: 'eager', impl: fnNot },
}
