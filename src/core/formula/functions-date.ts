import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue, EvalContext } from './evaluator.js'
import { parseIsoDate } from '../format.js'
import { coerceNumber, coerceString } from './evaluator.js'
import { expectArgs, scalars, single } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/**
 * Date functions. The model has no date kind: dates are ISO strings
 * (`yyyy-mm-dd`), matching TODAY()/NOW() and the date number formats, and
 * all arithmetic is in UTC days.
 */

const ISO_DAY_MS = 86_400_000

/**
 * Date argument: an ISO date or timestamp string as `parseIsoDate` reads it.
 * Zone-less text is UTC, so a formula gives the same result on every host.
 */
function toDate(value: CellValue): Date {
  if (value.kind === 'string') {
    const d = parseIsoDate(value.value)
    if (d) return d
    throw new FormulaError('#VALUE!', `cannot parse "${value.value}" as a date`)
  }
  if (value.kind === 'error') throw new FormulaError(value.code, value.detail)
  throw new FormulaError('#VALUE!', `expected a date string, got ${value.kind}`)
}

function isoDate(d: Date): string {
  return d.toISOString().slice(0, 10)
}

function utcDay(d: Date): number {
  return Math.floor(d.getTime() / ISO_DAY_MS)
}

function fnToday(_args: ArgValue[], context: EvalContext): CellValue {
  const d = context.now ? context.now() : new Date()
  return { kind: 'string', value: isoDate(d) }
}

function fnNow(_args: ArgValue[], context: EvalContext): CellValue {
  const d = context.now ? context.now() : new Date()
  return { kind: 'string', value: d.toISOString() }
}

function fnDate(args: ArgValue[]): CellValue {
  expectArgs('DATE', args, 3)
  const y = Math.trunc(coerceNumber(single(args[0])))
  const m = Math.trunc(coerceNumber(single(args[1])))
  const d = Math.trunc(coerceNumber(single(args[2])))
  const date = new Date(Date.UTC(y, m - 1, d))
  if (Number.isNaN(date.getTime())) throw new FormulaError('#NUM!', 'DATE produced an invalid date')
  return { kind: 'string', value: isoDate(date) }
}

function fnYear(args: ArgValue[]): CellValue {
  expectArgs('YEAR', args, 1)
  return { kind: 'number', value: toDate(single(args[0])).getUTCFullYear() }
}

function fnMonth(args: ArgValue[]): CellValue {
  expectArgs('MONTH', args, 1)
  return { kind: 'number', value: toDate(single(args[0])).getUTCMonth() + 1 }
}

function fnDay(args: ArgValue[]): CellValue {
  expectArgs('DAY', args, 1)
  return { kind: 'number', value: toDate(single(args[0])).getUTCDate() }
}

function fnEoMonth(args: ArgValue[]): CellValue {
  expectArgs('EOMONTH', args, 2)
  const d = toDate(single(args[0]))
  const months = Math.trunc(coerceNumber(single(args[1])))
  const result = new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() + months + 1, 0))
  return { kind: 'string', value: isoDate(result) }
}

function fnWeekday(args: ArgValue[]): CellValue {
  expectArgs('WEEKDAY', args, 1, 2)
  const d = toDate(single(args[0]))
  const type = args.length === 2 ? Math.trunc(coerceNumber(single(args[1]))) : 1
  const dow = d.getUTCDay() // 0=Sun..6=Sat
  // Type 1: Sun=1..Sat=7 (Excel default); type 2: Mon=1..Sun=7; type 3: Mon=0..Sun=6.
  if (type === 1) return { kind: 'number', value: dow + 1 }
  if (type === 2) return { kind: 'number', value: dow === 0 ? 7 : dow }
  if (type === 3) return { kind: 'number', value: dow === 0 ? 6 : dow - 1 }
  throw new FormulaError('#NUM!', `WEEKDAY return_type ${type} not supported (1, 2, or 3)`)
}

function fnWeekNum(args: ArgValue[]): CellValue {
  expectArgs('WEEKNUM', args, 1, 2)
  const d = toDate(single(args[0]))
  const jan1 = new Date(Date.UTC(d.getUTCFullYear(), 0, 1))
  // System 1 (Excel default): week containing Jan 1 is week 1, weeks start Sunday.
  const days = utcDay(d) - utcDay(jan1)
  return { kind: 'number', value: Math.floor((days + jan1.getUTCDay()) / 7) + 1 }
}

function isWeekend(d: Date): boolean {
  const dow = d.getUTCDay()
  return dow === 0 || dow === 6
}

function fnNetworkDays(args: ArgValue[]): CellValue {
  expectArgs('NETWORKDAYS', args, 2, 3)
  const start = toDate(single(args[0]))
  const end = toDate(single(args[1]))
  const holidays = new Set(
    args.length === 3
      ? scalars(args[2])
          .filter((v) => v.kind !== 'blank')
          .map((v) => isoDate(toDate(v)))
      : [],
  )
  const sign = utcDay(end) >= utcDay(start) ? 1 : -1
  const [from, to] = sign === 1 ? [start, end] : [end, start]
  let count = 0
  for (let day = utcDay(from); day <= utcDay(to); day++) {
    const d = new Date(day * ISO_DAY_MS)
    if (!isWeekend(d) && !holidays.has(isoDate(d))) count++
  }
  return { kind: 'number', value: count * sign }
}

function fnWorkday(args: ArgValue[]): CellValue {
  expectArgs('WORKDAY', args, 2, 3)
  const start = toDate(single(args[0]))
  let remaining = Math.trunc(coerceNumber(single(args[1])))
  const holidays = new Set(
    args.length === 3
      ? scalars(args[2])
          .filter((v) => v.kind !== 'blank')
          .map((v) => isoDate(toDate(v)))
      : [],
  )
  const step = remaining >= 0 ? 1 : -1
  remaining = Math.abs(remaining)
  let day = utcDay(start)
  while (remaining > 0) {
    day += step
    const d = new Date(day * ISO_DAY_MS)
    if (!isWeekend(d) && !holidays.has(isoDate(d))) remaining--
  }
  return { kind: 'string', value: isoDate(new Date(day * ISO_DAY_MS)) }
}

function fnDays(args: ArgValue[]): CellValue {
  expectArgs('DAYS', args, 2)
  const end = toDate(single(args[0]))
  const start = toDate(single(args[1]))
  return { kind: 'number', value: utcDay(end) - utcDay(start) }
}

function fnDatedIf(args: ArgValue[]): CellValue {
  expectArgs('DATEDIF', args, 3)
  const start = toDate(single(args[0]))
  const end = toDate(single(args[1]))
  if (end.getTime() < start.getTime()) throw new FormulaError('#NUM!', 'DATEDIF end date before start date')
  const unit = coerceString(single(args[2])).toUpperCase()
  if (unit === 'D') return { kind: 'number', value: utcDay(end) - utcDay(start) }
  let months = (end.getUTCFullYear() - start.getUTCFullYear()) * 12 + (end.getUTCMonth() - start.getUTCMonth())
  if (end.getUTCDate() < start.getUTCDate()) months -= 1
  if (unit === 'M') return { kind: 'number', value: months }
  if (unit === 'Y') return { kind: 'number', value: Math.floor(months / 12) }
  throw new FormulaError('#VALUE!', `DATEDIF unit "${unit}" not supported (Y, M, or D)`)
}

export const DATE_FUNCTIONS: Record<string, FunctionDefinition> = {
  TODAY: { name: 'TODAY', argMode: 'eager', impl: fnToday },
  NOW: { name: 'NOW', argMode: 'eager', impl: fnNow },
  DATE: { name: 'DATE', argMode: 'eager', impl: fnDate },
  YEAR: { name: 'YEAR', argMode: 'eager', impl: fnYear },
  MONTH: { name: 'MONTH', argMode: 'eager', impl: fnMonth },
  DAY: { name: 'DAY', argMode: 'eager', impl: fnDay },
  EOMONTH: { name: 'EOMONTH', argMode: 'eager', impl: fnEoMonth },
  WEEKDAY: { name: 'WEEKDAY', argMode: 'eager', impl: fnWeekday },
  WEEKNUM: { name: 'WEEKNUM', argMode: 'eager', impl: fnWeekNum },
  NETWORKDAYS: { name: 'NETWORKDAYS', argMode: 'spreadRanges', impl: fnNetworkDays },
  WORKDAY: { name: 'WORKDAY', argMode: 'spreadRanges', impl: fnWorkday },
  DAYS: { name: 'DAYS', argMode: 'eager', impl: fnDays },
  DATEDIF: { name: 'DATEDIF', argMode: 'eager', impl: fnDatedIf },
}
