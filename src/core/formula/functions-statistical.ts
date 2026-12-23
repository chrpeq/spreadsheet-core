import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { coerceNumber } from './evaluator.js'
import { expectArgs, numbersIn, single, truthy } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/** Statistical functions. */

function fnMedian(args: ArgValue[]): CellValue {
  const nums = numbersIn(args).sort((a, b) => a - b)
  if (nums.length === 0) throw new FormulaError('#NUM!', 'MEDIAN over no numeric values')
  const mid = Math.floor(nums.length / 2)
  return { kind: 'number', value: nums.length % 2 === 1 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2 }
}

function fnMode(args: ArgValue[]): CellValue {
  const nums = numbersIn(args)
  const counts = new Map<number, number>()
  for (const n of nums) counts.set(n, (counts.get(n) ?? 0) + 1)
  let best: number | null = null
  let bestCount = 1
  for (const n of nums) {
    const c = counts.get(n)!
    if (c > bestCount) {
      best = n
      bestCount = c
    }
  }
  if (best === null) throw new FormulaError('#N/A', 'MODE found no repeated value')
  return { kind: 'number', value: best }
}

function variance(nums: number[], population: boolean): number {
  if (nums.length < (population ? 1 : 2)) {
    throw new FormulaError('#DIV/0!', 'not enough numeric values for variance')
  }
  const mean = nums.reduce((s, n) => s + n, 0) / nums.length
  const ss = nums.reduce((s, n) => s + (n - mean) ** 2, 0)
  return ss / (population ? nums.length : nums.length - 1)
}

function fnStdev(args: ArgValue[]): CellValue {
  return { kind: 'number', value: Math.sqrt(variance(numbersIn(args), false)) }
}

function fnStdevP(args: ArgValue[]): CellValue {
  return { kind: 'number', value: Math.sqrt(variance(numbersIn(args), true)) }
}

function fnVar(args: ArgValue[]): CellValue {
  return { kind: 'number', value: variance(numbersIn(args), false) }
}

function fnVarP(args: ArgValue[]): CellValue {
  return { kind: 'number', value: variance(numbersIn(args), true) }
}

function fnPercentile(args: ArgValue[]): CellValue {
  expectArgs('PERCENTILE', args, 2)
  const nums = numbersIn([args[0]]).sort((a, b) => a - b)
  const k = coerceNumber(single(args[1]))
  if (nums.length === 0) throw new FormulaError('#NUM!', 'PERCENTILE over no numeric values')
  if (k < 0 || k > 1) throw new FormulaError('#NUM!', 'PERCENTILE k must be within 0..1')
  // Linear interpolation (Excel PERCENTILE.INC).
  const pos = k * (nums.length - 1)
  const lower = Math.floor(pos)
  const frac = pos - lower
  const value = lower + 1 < nums.length ? nums[lower] + frac * (nums[lower + 1] - nums[lower]) : nums[lower]
  return { kind: 'number', value }
}

function fnRank(args: ArgValue[]): CellValue {
  expectArgs('RANK', args, 2, 3)
  const x = coerceNumber(single(args[0]))
  const nums = numbersIn([args[1]])
  const ascending = args.length === 3 && truthy(single(args[2]))
  const sorted = nums.slice().sort((a, b) => (ascending ? a - b : b - a))
  const idx = sorted.indexOf(x)
  if (idx === -1) throw new FormulaError('#N/A', `RANK: ${x} not found in the range`)
  return { kind: 'number', value: idx + 1 }
}

function fnLarge(args: ArgValue[]): CellValue {
  expectArgs('LARGE', args, 2)
  const nums = numbersIn([args[0]]).sort((a, b) => b - a)
  const k = Math.trunc(coerceNumber(single(args[1])))
  if (k < 1 || k > nums.length) throw new FormulaError('#NUM!', `LARGE k=${k} outside 1..${nums.length}`)
  return { kind: 'number', value: nums[k - 1] }
}

function fnSmall(args: ArgValue[]): CellValue {
  expectArgs('SMALL', args, 2)
  const nums = numbersIn([args[0]]).sort((a, b) => a - b)
  const k = Math.trunc(coerceNumber(single(args[1])))
  if (k < 1 || k > nums.length) throw new FormulaError('#NUM!', `SMALL k=${k} outside 1..${nums.length}`)
  return { kind: 'number', value: nums[k - 1] }
}

export const STATISTICAL_FUNCTIONS: Record<string, FunctionDefinition> = {
  MEDIAN: { name: 'MEDIAN', argMode: 'spreadRanges', impl: fnMedian },
  MODE: { name: 'MODE', argMode: 'spreadRanges', impl: fnMode },
  STDEV: { name: 'STDEV', argMode: 'spreadRanges', impl: fnStdev },
  'STDEV.P': { name: 'STDEV.P', argMode: 'spreadRanges', impl: fnStdevP },
  STDEVP: { name: 'STDEVP', argMode: 'spreadRanges', impl: fnStdevP },
  VAR: { name: 'VAR', argMode: 'spreadRanges', impl: fnVar },
  'VAR.P': { name: 'VAR.P', argMode: 'spreadRanges', impl: fnVarP },
  VARP: { name: 'VARP', argMode: 'spreadRanges', impl: fnVarP },
  PERCENTILE: { name: 'PERCENTILE', argMode: 'spreadRanges', impl: fnPercentile },
  RANK: { name: 'RANK', argMode: 'spreadRanges', impl: fnRank },
  LARGE: { name: 'LARGE', argMode: 'spreadRanges', impl: fnLarge },
  SMALL: { name: 'SMALL', argMode: 'spreadRanges', impl: fnSmall },
}
