import type { CellValue } from '../workbook.js'
import { FormulaError } from './errors.js'
import type { ArgValue } from './evaluator.js'
import { formatCellValue } from '../format.js'
import { coerceNumber, coerceString } from './evaluator.js'
import { expectArgs, scalars, single, truthy } from './helpers.js'
import type { FunctionDefinition } from './functions.js'

/** Text functions. */

function fnLen(args: ArgValue[]): CellValue {
  expectArgs('LEN', args, 1)
  return { kind: 'number', value: coerceString(single(args[0])).length }
}

function fnConcat(args: ArgValue[]): CellValue {
  let out = ''
  for (const arg of args) {
    for (const v of scalars(arg)) {
      if (v.kind === 'blank') continue
      out += coerceString(v)
    }
  }
  return { kind: 'string', value: out }
}

function fnText(args: ArgValue[]): CellValue {
  expectArgs('TEXT', args, 2)
  const value = single(args[0])
  if (value.kind === 'error') throw new FormulaError(value.code, value.detail)
  const format = coerceString(single(args[1]))
  // Delegate to the shared display-format engine so =TEXT(...) matches
  // what a cell with that numberFormat renders.
  return { kind: 'string', value: formatCellValue(value, format) ?? coerceString(value) }
}

function fnLeft(args: ArgValue[]): CellValue {
  expectArgs('LEFT', args, 1, 2)
  const s = coerceString(single(args[0]))
  const n = args.length === 2 ? Math.max(0, Math.trunc(coerceNumber(single(args[1])))) : 1
  return { kind: 'string', value: s.slice(0, n) }
}

function fnRight(args: ArgValue[]): CellValue {
  expectArgs('RIGHT', args, 1, 2)
  const s = coerceString(single(args[0]))
  const n = args.length === 2 ? Math.max(0, Math.trunc(coerceNumber(single(args[1])))) : 1
  return { kind: 'string', value: n === 0 ? '' : s.slice(-n) }
}

function fnMid(args: ArgValue[]): CellValue {
  expectArgs('MID', args, 3)
  const s = coerceString(single(args[0]))
  const start = Math.trunc(coerceNumber(single(args[1])))
  const len = Math.trunc(coerceNumber(single(args[2])))
  if (start < 1 || len < 0) throw new FormulaError('#VALUE!', 'MID start must be >= 1 and length >= 0')
  return { kind: 'string', value: s.slice(start - 1, start - 1 + len) }
}

function fnTrim(args: ArgValue[]): CellValue {
  expectArgs('TRIM', args, 1)
  return { kind: 'string', value: coerceString(single(args[0])).replace(/ +/g, ' ').trim() }
}

function fnUpper(args: ArgValue[]): CellValue {
  expectArgs('UPPER', args, 1)
  return { kind: 'string', value: coerceString(single(args[0])).toUpperCase() }
}

function fnLower(args: ArgValue[]): CellValue {
  expectArgs('LOWER', args, 1)
  return { kind: 'string', value: coerceString(single(args[0])).toLowerCase() }
}

function fnProper(args: ArgValue[]): CellValue {
  expectArgs('PROPER', args, 1)
  const s = coerceString(single(args[0]))
    .toLowerCase()
    .replace(/(^|[^a-z0-9])([a-z])/g, (_, sep, ch) => `${sep}${ch.toUpperCase()}`)
  return { kind: 'string', value: s }
}

function fnSubstitute(args: ArgValue[]): CellValue {
  expectArgs('SUBSTITUTE', args, 3, 4)
  const s = coerceString(single(args[0]))
  const find = coerceString(single(args[1]))
  const repl = coerceString(single(args[2]))
  if (find === '') return { kind: 'string', value: s }
  if (args.length === 4) {
    const instance = Math.trunc(coerceNumber(single(args[3])))
    if (instance < 1) throw new FormulaError('#VALUE!', 'SUBSTITUTE instance must be >= 1')
    let idx = -1
    for (let n = 0; n < instance; n++) {
      idx = s.indexOf(find, idx + 1)
      if (idx === -1) return { kind: 'string', value: s }
    }
    return { kind: 'string', value: s.slice(0, idx) + repl + s.slice(idx + find.length) }
  }
  return { kind: 'string', value: s.split(find).join(repl) }
}

function fnReplace(args: ArgValue[]): CellValue {
  expectArgs('REPLACE', args, 4)
  const s = coerceString(single(args[0]))
  const start = Math.trunc(coerceNumber(single(args[1])))
  const len = Math.trunc(coerceNumber(single(args[2])))
  const repl = coerceString(single(args[3]))
  if (start < 1 || len < 0) throw new FormulaError('#VALUE!', 'REPLACE start must be >= 1 and length >= 0')
  return { kind: 'string', value: s.slice(0, start - 1) + repl + s.slice(start - 1 + len) }
}

function fnFind(args: ArgValue[]): CellValue {
  expectArgs('FIND', args, 2, 3)
  const find = coerceString(single(args[0]))
  const s = coerceString(single(args[1]))
  const start = args.length === 3 ? Math.trunc(coerceNumber(single(args[2]))) : 1
  if (start < 1) throw new FormulaError('#VALUE!', 'FIND start must be >= 1')
  const idx = s.indexOf(find, start - 1)
  if (idx === -1) throw new FormulaError('#VALUE!', `FIND: "${find}" not found`)
  return { kind: 'number', value: idx + 1 }
}

function fnSearch(args: ArgValue[]): CellValue {
  expectArgs('SEARCH', args, 2, 3)
  const find = coerceString(single(args[0])).toLowerCase()
  const s = coerceString(single(args[1])).toLowerCase()
  const start = args.length === 3 ? Math.trunc(coerceNumber(single(args[2]))) : 1
  if (start < 1) throw new FormulaError('#VALUE!', 'SEARCH start must be >= 1')
  const idx = s.indexOf(find, start - 1)
  if (idx === -1) throw new FormulaError('#VALUE!', `SEARCH: "${find}" not found`)
  return { kind: 'number', value: idx + 1 }
}

function fnRept(args: ArgValue[]): CellValue {
  expectArgs('REPT', args, 2)
  const s = coerceString(single(args[0]))
  const n = Math.trunc(coerceNumber(single(args[1])))
  if (n < 0) throw new FormulaError('#VALUE!', 'REPT count must be >= 0')
  if (s.length * n > 32_767) throw new FormulaError('#VALUE!', 'REPT result too long')
  return { kind: 'string', value: s.repeat(n) }
}

function fnValue(args: ArgValue[]): CellValue {
  expectArgs('VALUE', args, 1)
  return { kind: 'number', value: coerceNumber(single(args[0])) }
}

function fnTextJoin(args: ArgValue[]): CellValue {
  if (args.length < 3) throw new FormulaError('#VALUE!', `TEXTJOIN expects at least 3 arguments, got ${args.length}`)
  const delim = coerceString(single(args[0]))
  const ignoreEmpty = truthy(single(args[1]))
  const parts: string[] = []
  for (const arg of args.slice(2)) {
    for (const v of scalars(arg)) {
      if (v.kind === 'error') throw new FormulaError(v.code, v.detail)
      const s = v.kind === 'blank' ? '' : coerceString(v)
      if (ignoreEmpty && s === '') continue
      parts.push(s)
    }
  }
  return { kind: 'string', value: parts.join(delim) }
}

export const TEXT_FUNCTIONS: Record<string, FunctionDefinition> = {
  LEN: { name: 'LEN', argMode: 'eager', impl: fnLen },
  CONCAT: { name: 'CONCAT', argMode: 'spreadRanges', impl: fnConcat },
  TEXT: { name: 'TEXT', argMode: 'eager', impl: fnText },
  LEFT: { name: 'LEFT', argMode: 'eager', impl: fnLeft },
  RIGHT: { name: 'RIGHT', argMode: 'eager', impl: fnRight },
  MID: { name: 'MID', argMode: 'eager', impl: fnMid },
  TRIM: { name: 'TRIM', argMode: 'eager', impl: fnTrim },
  UPPER: { name: 'UPPER', argMode: 'eager', impl: fnUpper },
  LOWER: { name: 'LOWER', argMode: 'eager', impl: fnLower },
  PROPER: { name: 'PROPER', argMode: 'eager', impl: fnProper },
  SUBSTITUTE: { name: 'SUBSTITUTE', argMode: 'eager', impl: fnSubstitute },
  REPLACE: { name: 'REPLACE', argMode: 'eager', impl: fnReplace },
  FIND: { name: 'FIND', argMode: 'eager', impl: fnFind },
  SEARCH: { name: 'SEARCH', argMode: 'eager', impl: fnSearch },
  REPT: { name: 'REPT', argMode: 'eager', impl: fnRept },
  VALUE: { name: 'VALUE', argMode: 'eager', impl: fnValue },
  TEXTJOIN: { name: 'TEXTJOIN', argMode: 'spreadRanges', impl: fnTextJoin },
}
