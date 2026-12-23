import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { parseDecimalText } from '../coerce.js'
import { expectArgs, scalars, single } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/** Conditional aggregates: SUMIF(S), COUNTIF(S), AVERAGEIF(S) and their criterion syntax. */

/**
 * Excel-style criterion matcher: ">5", ">=5", "<5", "<=5", "<>5", "=x",
 * bare values, and text with `*` / `?` wildcards.
 */
function buildCriterion(criterion: CellValue): (v: CellValue) => boolean {
  if (criterion.kind === 'number') {
    return (v) => v.kind === 'number' && v.value === criterion.value
  }
  if (criterion.kind === 'boolean') {
    return (v) => v.kind === 'boolean' && v.value === criterion.value
  }
  if (criterion.kind === 'blank') {
    return (v) => v.kind === 'blank'
  }
  if (criterion.kind === 'error') {
    throw new FormulaError(criterion.code, criterion.detail)
  }
  const text = criterion.value
  const opMatch = /^(<=|>=|<>|=|<|>)(.*)$/.exec(text)
  if (opMatch) {
    const [, op, rest] = opMatch
    const num = parseDecimalText(rest)
    if (num !== null) {
      return (v) => {
        const n = criterionNumber(v)
        if (n === null) return false
        switch (op) {
          case '>':
            return n > num
          case '>=':
            return n >= num
          case '<':
            return n < num
          case '<=':
            return n <= num
          case '<>':
            return n !== num
          default:
            return n === num
        }
      }
    }
    // Text comparison for = / <>
    if (op === '=' || op === '<>') {
      const target = rest.toLowerCase()
      return (v) => {
        const s = v.kind === 'string' ? v.value.toLowerCase() : v.kind === 'blank' ? '' : null
        if (s === null) return op === '<>'
        return op === '=' ? s === target : s !== target
      }
    }
    return () => false
  }
  if (text.includes('*') || text.includes('?')) {
    const re = new RegExp(
      `^${text
        .replace(/[.+^${}()|[\]\\]/g, '\\$&')
        .replace(/\*/g, '.*')
        .replace(/\?/g, '.')}$`,
      'i',
    )
    return (v) => v.kind === 'string' && re.test(v.value)
  }
  const target = text.toLowerCase()
  return (v) => v.kind === 'string' && v.value.toLowerCase() === target
}

/** Numeric view of a tested value for a numeric criterion; text that is not a number never matches. */
function criterionNumber(v: CellValue): number | null {
  if (v.kind === 'number') return v.value
  if (v.kind === 'boolean') return v.value ? 1 : 0
  if (v.kind === 'string') return parseDecimalText(v.value)
  return null
}

function pairwise(
  name: string,
  rangeArg: ArgValue,
  valueArg: ArgValue | undefined,
): { tests: CellValue[]; values: CellValue[] } {
  const tests = scalars(rangeArg)
  const values = valueArg === undefined ? tests : scalars(valueArg)
  if (values.length !== tests.length) {
    throw new FormulaError('#VALUE!', `${name} ranges must be the same size (${tests.length} vs ${values.length})`)
  }
  return { tests, values }
}

function fnSumIf(args: ArgValue[]): CellValue {
  expectArgs('SUMIF', args, 2, 3)
  const match = buildCriterion(single(args[1]))
  const { tests, values } = pairwise('SUMIF', args[0], args[2])
  let sum = 0
  tests.forEach((t, i) => {
    if (!match(t)) return
    const v = values[i]
    if (v.kind === 'number') sum += v.value
  })
  return { kind: 'number', value: sum }
}

/** Shared core for SUMIFS / COUNTIFS / AVERAGEIFS: pairs of (range, criterion). */
function multiCriteriaMask(name: string, args: ArgValue[], firstPairIndex: number): boolean[] {
  if ((args.length - firstPairIndex) % 2 !== 0 || args.length - firstPairIndex < 2) {
    throw new FormulaError('#VALUE!', `${name} expects (range, criterion) pairs`)
  }
  let mask: boolean[] | null = null
  for (let i = firstPairIndex; i < args.length; i += 2) {
    const tests = scalars(args[i])
    const match = buildCriterion(single(args[i + 1]))
    if (mask === null) mask = tests.map(() => true)
    if (tests.length !== mask.length) {
      throw new FormulaError('#VALUE!', `${name} criteria ranges must be the same size`)
    }
    tests.forEach((t, idx) => {
      if (!match(t)) mask![idx] = false
    })
  }
  return mask ?? []
}

function fnSumIfs(args: ArgValue[]): CellValue {
  if (args.length < 3) throw new FormulaError('#VALUE!', `SUMIFS expects at least 3 arguments, got ${args.length}`)
  const values = scalars(args[0])
  const mask = multiCriteriaMask('SUMIFS', args, 1)
  if (mask.length !== values.length) throw new FormulaError('#VALUE!', 'SUMIFS ranges must be the same size')
  let sum = 0
  values.forEach((v, i) => {
    if (mask[i] && v.kind === 'number') sum += v.value
  })
  return { kind: 'number', value: sum }
}

function fnCountIf(args: ArgValue[]): CellValue {
  expectArgs('COUNTIF', args, 2)
  const match = buildCriterion(single(args[1]))
  return { kind: 'number', value: scalars(args[0]).filter(match).length }
}

function fnCountIfs(args: ArgValue[]): CellValue {
  const mask = multiCriteriaMask('COUNTIFS', args, 0)
  return { kind: 'number', value: mask.filter(Boolean).length }
}

function fnAverageIf(args: ArgValue[]): CellValue {
  expectArgs('AVERAGEIF', args, 2, 3)
  const match = buildCriterion(single(args[1]))
  const { tests, values } = pairwise('AVERAGEIF', args[0], args[2])
  let sum = 0
  let count = 0
  tests.forEach((t, i) => {
    if (!match(t)) return
    const v = values[i]
    if (v.kind === 'number') {
      sum += v.value
      count += 1
    }
  })
  if (count === 0) throw new FormulaError('#DIV/0!', 'AVERAGEIF matched no numeric cells')
  return { kind: 'number', value: sum / count }
}

function fnAverageIfs(args: ArgValue[]): CellValue {
  if (args.length < 3) throw new FormulaError('#VALUE!', `AVERAGEIFS expects at least 3 arguments, got ${args.length}`)
  const values = scalars(args[0])
  const mask = multiCriteriaMask('AVERAGEIFS', args, 1)
  if (mask.length !== values.length) throw new FormulaError('#VALUE!', 'AVERAGEIFS ranges must be the same size')
  let sum = 0
  let count = 0
  values.forEach((v, i) => {
    if (mask[i] && v.kind === 'number') {
      sum += v.value
      count += 1
    }
  })
  if (count === 0) throw new FormulaError('#DIV/0!', 'AVERAGEIFS matched no numeric cells')
  return { kind: 'number', value: sum / count }
}

export const CONDITIONAL_FUNCTIONS: Record<string, FunctionDefinition> = {
  SUMIF: { name: 'SUMIF', argMode: 'spreadRanges', impl: fnSumIf },
  SUMIFS: { name: 'SUMIFS', argMode: 'spreadRanges', impl: fnSumIfs },
  COUNTIF: { name: 'COUNTIF', argMode: 'spreadRanges', impl: fnCountIf },
  COUNTIFS: { name: 'COUNTIFS', argMode: 'spreadRanges', impl: fnCountIfs },
  AVERAGEIF: { name: 'AVERAGEIF', argMode: 'spreadRanges', impl: fnAverageIf },
  AVERAGEIFS: { name: 'AVERAGEIFS', argMode: 'spreadRanges', impl: fnAverageIfs },
}
