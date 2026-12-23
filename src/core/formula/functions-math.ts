import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { coerceNumber } from './evaluator.js'
import { expectArgs, roundDirected, roundHalfAwayFromZero, single } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/** Math functions. */

function unaryNumber(name: string, args: ArgValue[], f: (x: number) => number): CellValue {
  expectArgs(name, args, 1)
  const result = f(coerceNumber(single(args[0])))
  if (!Number.isFinite(result)) throw new FormulaError('#NUM!', `${name} produced a non-finite result`)
  return { kind: 'number', value: result }
}

function fnRound(args: ArgValue[]): CellValue {
  expectArgs('ROUND', args, 1, 2)
  const x = coerceNumber(single(args[0]))
  const digits = args.length === 2 ? Math.trunc(coerceNumber(single(args[1]))) : 0
  return { kind: 'number', value: roundHalfAwayFromZero(x, digits) }
}

function fnAbs(args: ArgValue[]): CellValue {
  expectArgs('ABS', args, 1)
  return { kind: 'number', value: Math.abs(coerceNumber(single(args[0]))) }
}

function fnMod(args: ArgValue[]): CellValue {
  expectArgs('MOD', args, 2)
  const x = coerceNumber(single(args[0]))
  const d = coerceNumber(single(args[1]))
  if (d === 0) throw new FormulaError('#DIV/0!', 'MOD divisor is zero')
  // Excel MOD takes the sign of the divisor.
  return { kind: 'number', value: ((x % d) + d) % d }
}

function fnPower(args: ArgValue[]): CellValue {
  expectArgs('POWER', args, 2)
  const result = Math.pow(coerceNumber(single(args[0])), coerceNumber(single(args[1])))
  if (!Number.isFinite(result)) throw new FormulaError('#NUM!', 'POWER produced a non-finite result')
  return { kind: 'number', value: result }
}

function fnRoundDirected(name: string, args: ArgValue[], direction: 'up' | 'down'): CellValue {
  expectArgs(name, args, 1, 2)
  const x = coerceNumber(single(args[0]))
  const digits = args.length === 2 ? Math.trunc(coerceNumber(single(args[1]))) : 0
  return { kind: 'number', value: roundDirected(x, digits, direction) }
}

function ceilingFloor(name: string, args: ArgValue[], f: (x: number) => number): CellValue {
  expectArgs(name, args, 1, 2)
  const x = coerceNumber(single(args[0]))
  const significance = args.length === 2 ? coerceNumber(single(args[1])) : 1
  if (significance === 0) return { kind: 'number', value: 0 }
  return { kind: 'number', value: f(x / significance) * significance }
}

function fnLog(args: ArgValue[]): CellValue {
  expectArgs('LOG', args, 1, 2)
  const x = coerceNumber(single(args[0]))
  const base = args.length === 2 ? coerceNumber(single(args[1])) : 10
  const result = Math.log(x) / Math.log(base)
  if (!Number.isFinite(result)) throw new FormulaError('#NUM!', 'LOG produced a non-finite result')
  return { kind: 'number', value: result }
}

function fnPi(args: ArgValue[]): CellValue {
  expectArgs('PI', args, 0, 0)
  return { kind: 'number', value: Math.PI }
}

export const MATH_FUNCTIONS: Record<string, FunctionDefinition> = {
  ROUND: { name: 'ROUND', argMode: 'eager', impl: fnRound },
  ABS: { name: 'ABS', argMode: 'eager', impl: fnAbs },
  MOD: { name: 'MOD', argMode: 'eager', impl: fnMod },
  POWER: { name: 'POWER', argMode: 'eager', impl: fnPower },
  SQRT: { name: 'SQRT', argMode: 'eager', impl: (args) => unaryNumber('SQRT', args, Math.sqrt) },
  CEILING: { name: 'CEILING', argMode: 'eager', impl: (args) => ceilingFloor('CEILING', args, Math.ceil) },
  FLOOR: { name: 'FLOOR', argMode: 'eager', impl: (args) => ceilingFloor('FLOOR', args, Math.floor) },
  INT: { name: 'INT', argMode: 'eager', impl: (args) => unaryNumber('INT', args, Math.floor) },
  TRUNC: { name: 'TRUNC', argMode: 'eager', impl: (args) => unaryNumber('TRUNC', args, Math.trunc) },
  ROUNDUP: { name: 'ROUNDUP', argMode: 'eager', impl: (args) => fnRoundDirected('ROUNDUP', args, 'up') },
  ROUNDDOWN: { name: 'ROUNDDOWN', argMode: 'eager', impl: (args) => fnRoundDirected('ROUNDDOWN', args, 'down') },
  SIGN: { name: 'SIGN', argMode: 'eager', impl: (args) => unaryNumber('SIGN', args, Math.sign) },
  EXP: { name: 'EXP', argMode: 'eager', impl: (args) => unaryNumber('EXP', args, Math.exp) },
  LN: { name: 'LN', argMode: 'eager', impl: (args) => unaryNumber('LN', args, Math.log) },
  LOG: { name: 'LOG', argMode: 'eager', impl: fnLog },
  LOG10: { name: 'LOG10', argMode: 'eager', impl: (args) => unaryNumber('LOG10', args, Math.log10) },
  PI: { name: 'PI', argMode: 'eager', impl: fnPi },
}
