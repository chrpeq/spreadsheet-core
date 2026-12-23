import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { coerceNumber, isRangeArg } from './evaluator.js'
import { expectArgs, scalars, single, truthy } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/** Error handling and lookups: IFERROR, VLOOKUP, XLOOKUP, INDEX, MATCH. */

function fnIfError(args: ArgValue[]): CellValue {
  expectArgs('IFERROR', args, 2)
  const value = single(args[0])
  return value.kind === 'error' ? single(args[1]) : value
}

function valuesEqual(a: CellValue, b: CellValue): boolean {
  if (a.kind === 'number' && b.kind === 'number') return a.value === b.value
  if (a.kind === 'string' && b.kind === 'string') return a.value.toLowerCase() === b.value.toLowerCase()
  if (a.kind === 'boolean' && b.kind === 'boolean') return a.value === b.value
  if (a.kind === 'blank' && b.kind === 'blank') return true
  return false
}

function fnVlookup(args: ArgValue[]): CellValue {
  expectArgs('VLOOKUP', args, 3, 4)
  const needle = single(args[0])
  const table = args[1]
  if (!isRangeArg(table)) throw new FormulaError('#VALUE!', 'VLOOKUP table_array must be a range')
  const colIndex = Math.trunc(coerceNumber(single(args[2])))
  if (colIndex < 1 || colIndex > table.columns)
    throw new FormulaError('#REF!', `VLOOKUP col_index ${colIndex} outside table (${table.columns} columns)`)
  const exact = args.length === 4 ? !truthy(single(args[3])) : false
  if (!exact) {
    // Approximate mode: assumes ascending first column; last value <= needle.
    let best: CellValue | null = null
    for (const row of table.values) {
      const key = row[0]
      if (key.kind === 'number' && needle.kind === 'number') {
        if (key.value <= needle.value) best = row[colIndex - 1]
        else break
      } else if (valuesEqual(key, needle)) {
        best = row[colIndex - 1]
      }
    }
    if (best === null) throw new FormulaError('#N/A', 'VLOOKUP found no match')
    return best
  }
  for (const row of table.values) {
    if (valuesEqual(row[0], needle)) return row[colIndex - 1]
  }
  throw new FormulaError('#N/A', 'VLOOKUP found no exact match')
}

function fnXlookup(args: ArgValue[]): CellValue {
  expectArgs('XLOOKUP', args, 3, 4)
  const needle = single(args[0])
  const lookup = scalars(args[1])
  const returns = scalars(args[2])
  if (lookup.length !== returns.length) throw new FormulaError('#VALUE!', 'XLOOKUP arrays must be the same size')
  const idx = lookup.findIndex((v) => valuesEqual(v, needle))
  if (idx === -1) {
    if (args.length === 4) return single(args[3])
    throw new FormulaError('#N/A', 'XLOOKUP found no match')
  }
  return returns[idx]
}

function fnIndex(args: ArgValue[]): CellValue {
  expectArgs('INDEX', args, 2, 3)
  const table = args[0]
  if (!isRangeArg(table)) throw new FormulaError('#VALUE!', 'INDEX array must be a range')
  const rowNum = Math.trunc(coerceNumber(single(args[1])))
  const colNum = args.length === 3 ? Math.trunc(coerceNumber(single(args[2]))) : 1
  if (rowNum < 1 || rowNum > table.rows || colNum < 1 || colNum > table.columns) {
    throw new FormulaError('#REF!', `INDEX (${rowNum}, ${colNum}) outside ${table.rows}×${table.columns} range`)
  }
  return table.values[rowNum - 1][colNum - 1]
}

function fnMatch(args: ArgValue[]): CellValue {
  expectArgs('MATCH', args, 2, 3)
  const needle = single(args[0])
  const haystack = scalars(args[1])
  const mode = args.length === 3 ? Math.trunc(coerceNumber(single(args[2]))) : 1
  if (mode === 0) {
    const idx = haystack.findIndex((v) => valuesEqual(v, needle))
    if (idx === -1) throw new FormulaError('#N/A', 'MATCH found no exact match')
    return { kind: 'number', value: idx + 1 }
  }
  if (needle.kind !== 'number') throw new FormulaError('#N/A', 'MATCH approximate modes need a numeric lookup value')
  // mode 1 (ascending data): position of the largest value <= needle.
  // mode -1 (descending data): position of the smallest value >= needle.
  // Both scan in order and stop at the first value past the needle, as
  // Excel does on sorted data.
  let bestIdx = -1
  for (let i = 0; i < haystack.length; i += 1) {
    const v = haystack[i]
    if (v.kind !== 'number') continue
    const inRange = mode > 0 ? v.value <= needle.value : v.value >= needle.value
    if (!inRange) break
    bestIdx = i
  }
  if (bestIdx === -1) throw new FormulaError('#N/A', 'MATCH found no match')
  return { kind: 'number', value: bestIdx + 1 }
}

export const LOOKUP_FUNCTIONS: Record<string, FunctionDefinition> = {
  IFERROR: { name: 'IFERROR', argMode: 'lazy', impl: fnIfError },
  VLOOKUP: { name: 'VLOOKUP', argMode: 'rangeAware', impl: fnVlookup },
  XLOOKUP: { name: 'XLOOKUP', argMode: 'spreadRanges', impl: fnXlookup },
  INDEX: { name: 'INDEX', argMode: 'rangeAware', impl: fnIndex },
  MATCH: { name: 'MATCH', argMode: 'spreadRanges', impl: fnMatch },
}
