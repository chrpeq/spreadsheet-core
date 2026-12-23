import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { coerceNumber } from './evaluator.js'
import { expectArgs, numbersIn, scalars, single } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/** Financial functions: PMT, FV, PV, NPV, IRR, RATE. */

function fnPmt(args: ArgValue[]): CellValue {
  expectArgs('PMT', args, 3, 5)
  const rate = coerceNumber(single(args[0]))
  const nper = coerceNumber(single(args[1]))
  const pv = coerceNumber(single(args[2]))
  const fv = args.length >= 4 ? coerceNumber(single(args[3])) : 0
  const type = args.length === 5 ? Math.trunc(coerceNumber(single(args[4]))) : 0
  if (nper === 0) throw new FormulaError('#DIV/0!', 'PMT nper is zero')
  if (rate === 0) return { kind: 'number', value: -(pv + fv) / nper }
  const pow = Math.pow(1 + rate, nper)
  const pmt = -(pv * pow + fv) / ((pow - 1) / rate) / (type === 1 ? 1 + rate : 1)
  return { kind: 'number', value: pmt }
}

function fnFv(args: ArgValue[]): CellValue {
  expectArgs('FV', args, 3, 5)
  const rate = coerceNumber(single(args[0]))
  const nper = coerceNumber(single(args[1]))
  const pmt = coerceNumber(single(args[2]))
  const pv = args.length >= 4 ? coerceNumber(single(args[3])) : 0
  const type = args.length === 5 ? Math.trunc(coerceNumber(single(args[4]))) : 0
  if (rate === 0) return { kind: 'number', value: -(pv + pmt * nper) }
  const pow = Math.pow(1 + rate, nper)
  return { kind: 'number', value: -(pv * pow + pmt * (1 + rate * type) * ((pow - 1) / rate)) }
}

function fnPv(args: ArgValue[]): CellValue {
  expectArgs('PV', args, 3, 5)
  const rate = coerceNumber(single(args[0]))
  const nper = coerceNumber(single(args[1]))
  const pmt = coerceNumber(single(args[2]))
  const fv = args.length >= 4 ? coerceNumber(single(args[3])) : 0
  const type = args.length === 5 ? Math.trunc(coerceNumber(single(args[4]))) : 0
  if (rate === 0) return { kind: 'number', value: -(fv + pmt * nper) }
  const pow = Math.pow(1 + rate, nper)
  return { kind: 'number', value: -(fv + pmt * (1 + rate * type) * ((pow - 1) / rate)) / pow }
}

function fnNpv(args: ArgValue[]): CellValue {
  if (args.length < 2) throw new FormulaError('#VALUE!', `NPV expects at least 2 arguments, got ${args.length}`)
  const rate = coerceNumber(single(args[0]))
  if (rate === -1) throw new FormulaError('#DIV/0!', 'NPV rate of -100%')
  let npv = 0
  let period = 1
  for (const arg of args.slice(1)) {
    for (const v of scalars(arg)) {
      if (v.kind === 'error') throw new FormulaError(v.code, v.detail)
      if (v.kind === 'number') {
        npv += v.value / Math.pow(1 + rate, period)
        period++
      }
    }
  }
  return { kind: 'number', value: npv }
}

function npvAt(rate: number, flows: number[]): number {
  return flows.reduce((sum, flow, i) => sum + flow / Math.pow(1 + rate, i), 0)
}

function fnIrr(args: ArgValue[]): CellValue {
  expectArgs('IRR', args, 1, 2)
  const flows = numbersIn([args[0]])
  if (!flows.some((f) => f > 0) || !flows.some((f) => f < 0)) {
    throw new FormulaError('#NUM!', 'IRR needs at least one positive and one negative cash flow')
  }
  let rate = args.length === 2 ? coerceNumber(single(args[1])) : 0.1
  // Newton-Raphson from the guess; gives up with #NUM! when the step
  // leaves the domain (rate <= -100%) or 100 iterations do not converge.
  for (let i = 0; i < 100; i++) {
    const value = npvAt(rate, flows)
    if (Math.abs(value) < 1e-9) return { kind: 'number', value: rate }
    const delta = 1e-6
    const derivative = (npvAt(rate + delta, flows) - value) / delta
    if (derivative === 0) break
    const next = rate - value / derivative
    if (!Number.isFinite(next) || next <= -1) break
    if (Math.abs(next - rate) < 1e-10) return { kind: 'number', value: next }
    rate = next
  }
  throw new FormulaError('#NUM!', 'IRR did not converge')
}

function fnRate(args: ArgValue[]): CellValue {
  expectArgs('RATE', args, 3, 6)
  const nper = coerceNumber(single(args[0]))
  const pmt = coerceNumber(single(args[1]))
  const pv = coerceNumber(single(args[2]))
  const fv = args.length >= 4 ? coerceNumber(single(args[3])) : 0
  const type = args.length >= 5 ? Math.trunc(coerceNumber(single(args[4]))) : 0
  let rate = args.length === 6 ? coerceNumber(single(args[5])) : 0.1
  const f = (r: number): number => {
    if (r === 0) return pv + pmt * nper + fv
    const pow = Math.pow(1 + r, nper)
    return pv * pow + pmt * (1 + r * type) * ((pow - 1) / r) + fv
  }
  for (let i = 0; i < 100; i++) {
    const value = f(rate)
    if (Math.abs(value) < 1e-9) return { kind: 'number', value: rate }
    const delta = 1e-6
    const derivative = (f(rate + delta) - value) / delta
    if (derivative === 0) break
    const next = rate - value / derivative
    if (!Number.isFinite(next) || next <= -1) break
    if (Math.abs(next - rate) < 1e-10) return { kind: 'number', value: next }
    rate = next
  }
  throw new FormulaError('#NUM!', 'RATE did not converge')
}

export const FINANCIAL_FUNCTIONS: Record<string, FunctionDefinition> = {
  PMT: { name: 'PMT', argMode: 'eager', impl: fnPmt },
  FV: { name: 'FV', argMode: 'eager', impl: fnFv },
  PV: { name: 'PV', argMode: 'eager', impl: fnPv },
  NPV: { name: 'NPV', argMode: 'spreadRanges', impl: fnNpv },
  IRR: { name: 'IRR', argMode: 'spreadRanges', impl: fnIrr },
  RATE: { name: 'RATE', argMode: 'eager', impl: fnRate },
}
