import type { CellValue } from '../workbook.js'
import { parseDecimalText } from '../coerce.js'
import { FormulaError } from './errors.js'
import type { FormulaNode } from './ast.js'
import { assertRangeWithinLimit } from './limits.js'
import { FUNCTION_REGISTRY, type ArgEvalMode } from './functions.js'

export type EvalContext = {
  /**
   * Resolve a cell reference. `sheetName === null` means "the active sheet"
   * (the engine doesn't know which sheet that is — the caller pins it
   * before invoking the evaluator).
   */
  getCellValue: (sheetName: string | null, row: number, column: number) => CellValue
  /** UTC ISO string used by TODAY() / NOW(); injected for deterministic tests. */
  now?: () => Date
  /**
   * Resolve a named range. `undefined` = unknown name (#NAME?);
   * `null` = name exists but span deleted (#REF!). Optional — contexts
   * without named-range support treat every name as unknown.
   */
  resolveName?: (name: string) =>
    | {
        sheetName: string
        startRow: number
        endRow: number
        startColumn: number
        endColumn: number
      }
    | null
    | undefined
}

export function evaluate(node: FormulaNode, context: EvalContext): CellValue {
  try {
    return evalNode(node, context)
  } catch (err) {
    if (err instanceof FormulaError) {
      return { kind: 'error', code: err.code, detail: err.detail }
    }
    return { kind: 'error', code: '#VALUE!', detail: err instanceof Error ? err.message : String(err) }
  }
}

export function evalNode(node: FormulaNode, context: EvalContext): CellValue {
  switch (node.kind) {
    case 'literal':
      return literalToValue(node.literal)
    case 'reference': {
      return context.getCellValue(node.sheetName, node.row, node.column)
    }
    case 'range':
      // A bare range expression resolves to its top-left cell when used in a
      // scalar context (Excel-compatible "implicit intersection lite"). The
      // function-call path handles ranges specially via flattenRange().
      return context.getCellValue(node.sheetName, node.startRow, node.startColumn)
    case 'name':
      // Same scalar semantics as a literal range, post-resolution.
      return evalNode(nameToRangeNode(node.name, context), context)
    case 'error':
      return { kind: 'error', code: node.code }
    case 'unary': {
      const inner = evalNode(node.operand, context)
      switch (node.op) {
        case 'neg': {
          const n = coerceNumber(inner)
          return { kind: 'number', value: -n }
        }
        case 'plus': {
          const n = coerceNumber(inner)
          return { kind: 'number', value: n }
        }
        case 'percent': {
          const n = coerceNumber(inner)
          return { kind: 'number', value: n / 100 }
        }
      }
      throw new FormulaError('#VALUE!', `unknown unary op: ${(node as { op: string }).op}`)
    }
    case 'binary': {
      const left = evalNode(node.left, context)
      const right = evalNode(node.right, context)
      return applyBinary(node.op, left, right)
    }
    case 'call':
      return callFunction(node.name, node.args, context)
  }
}

function literalToValue(literal: {
  kind: 'number' | 'string' | 'boolean'
  value: number | string | boolean
}): CellValue {
  switch (literal.kind) {
    case 'number':
      return { kind: 'number', value: literal.value as number }
    case 'string':
      return { kind: 'string', value: literal.value as string }
    case 'boolean':
      return { kind: 'boolean', value: literal.value as boolean }
  }
}

export function coerceNumber(value: CellValue): number {
  switch (value.kind) {
    case 'number':
      return value.value
    case 'boolean':
      return value.value ? 1 : 0
    case 'blank':
      return 0
    case 'string': {
      const n = parseDecimalText(value.value)
      if (n === null) {
        throw new FormulaError('#VALUE!', `cannot coerce string "${value.value}" to number`)
      }
      return n
    }
    case 'error':
      throw new FormulaError(value.code, value.detail)
  }
}

export function coerceString(value: CellValue): string {
  switch (value.kind) {
    case 'string':
      return value.value
    case 'number':
      return String(value.value)
    case 'boolean':
      return value.value ? 'TRUE' : 'FALSE'
    case 'blank':
      return ''
    case 'error':
      throw new FormulaError(value.code, value.detail)
  }
}

export function coerceBoolean(value: CellValue): boolean {
  switch (value.kind) {
    case 'boolean':
      return value.value
    case 'number':
      return value.value !== 0
    case 'blank':
      return false
    case 'string': {
      const s = value.value.toUpperCase().trim()
      if (s === 'TRUE') return true
      if (s === 'FALSE') return false
      throw new FormulaError('#VALUE!', `cannot coerce string "${value.value}" to boolean`)
    }
    case 'error':
      throw new FormulaError(value.code, value.detail)
  }
}

function applyBinary(
  op: 'add' | 'sub' | 'mul' | 'div' | 'pow' | 'concat' | 'eq' | 'ne' | 'lt' | 'le' | 'gt' | 'ge',
  left: CellValue,
  right: CellValue,
): CellValue {
  if (op === 'concat') {
    return { kind: 'string', value: coerceString(left) + coerceString(right) }
  }
  if (op === 'eq' || op === 'ne' || op === 'lt' || op === 'le' || op === 'gt' || op === 'ge') {
    return compare(op, left, right)
  }
  const a = coerceNumber(left)
  const b = coerceNumber(right)
  switch (op) {
    case 'add':
      return finiteNumber(a + b, 'addition')
    case 'sub':
      return finiteNumber(a - b, 'subtraction')
    case 'mul':
      return finiteNumber(a * b, 'multiplication')
    case 'div':
      if (b === 0) throw new FormulaError('#DIV/0!', 'division by zero')
      return finiteNumber(a / b, 'division')
    case 'pow':
      return finiteNumber(Math.pow(a, b), 'exponentiation')
  }
}

/**
 * Every numeric result must be finite: the cell model, the snapshot
 * validator and JSON all reject NaN and ±Infinity, so an overflow such as
 * `=2^1024` is the `#NUM!` error, never a value that cannot be stored.
 */
function finiteNumber(value: number, what: string): CellValue {
  if (!Number.isFinite(value)) throw new FormulaError('#NUM!', `${what} produced a non-finite result`)
  return { kind: 'number', value }
}

function compare(op: 'eq' | 'ne' | 'lt' | 'le' | 'gt' | 'ge', left: CellValue, right: CellValue): CellValue {
  if (left.kind === 'error') throw new FormulaError(left.code, left.detail)
  if (right.kind === 'error') throw new FormulaError(right.code, right.detail)

  let cmp: number
  if (left.kind === 'number' && right.kind === 'number') {
    cmp = left.value === right.value ? 0 : left.value < right.value ? -1 : 1
  } else if (left.kind === 'boolean' || right.kind === 'boolean') {
    // Booleans sort above numbers and strings in Excel.
    const lk = left.kind === 'boolean' ? 2 : left.kind === 'number' ? 0 : 1
    const rk = right.kind === 'boolean' ? 2 : right.kind === 'number' ? 0 : 1
    if (lk !== rk) cmp = lk < rk ? -1 : 1
    else if (left.kind === 'boolean' && right.kind === 'boolean') {
      cmp = left.value === right.value ? 0 : left.value ? 1 : -1
    } else {
      cmp = compareString(coerceString(left), coerceString(right))
    }
  } else {
    cmp = compareString(coerceString(left), coerceString(right))
  }

  let result: boolean
  switch (op) {
    case 'eq':
      result = cmp === 0
      break
    case 'ne':
      result = cmp !== 0
      break
    case 'lt':
      result = cmp < 0
      break
    case 'le':
      result = cmp <= 0
      break
    case 'gt':
      result = cmp > 0
      break
    case 'ge':
      result = cmp >= 0
      break
  }
  return { kind: 'boolean', value: result }
}

/**
 * Case-insensitive comparison by code point. Deliberately not
 * `localeCompare`: the result must not depend on the host's locale, or a
 * replay on another machine could order two strings differently.
 */
function compareString(a: string, b: string): number {
  const ua = a.toUpperCase()
  const ub = b.toUpperCase()
  return ua < ub ? -1 : ua > ub ? 1 : 0
}

// ── Function call dispatch ─────────────────────────────────────────────

/** 2D range argument for shape-aware functions (VLOOKUP, INDEX). */
export type RangeArg = { kind: 'rangeArg'; rows: number; columns: number; values: CellValue[][] }

export type ArgValue = CellValue | CellValue[] | RangeArg

export function isRangeArg(arg: ArgValue): arg is RangeArg {
  return !Array.isArray(arg) && arg.kind === 'rangeArg'
}

function callFunction(name: string, args: FormulaNode[], context: EvalContext): CellValue {
  const def = FUNCTION_REGISTRY[name]
  if (!def) throw new FormulaError('#NAME?', `unknown function: ${name}`)
  const argValues = evalCallArgs(args, def.argMode, context)
  const result = def.impl(argValues, context)
  return result.kind === 'number' ? finiteNumber(result.value, name) : result
}

function evalCallArgs(args: FormulaNode[], mode: ArgEvalMode, context: EvalContext): ArgValue[] {
  return args.map((rawArg) => {
    // Named ranges behave exactly like the range they resolve to in every
    // arg mode. Resolution errors (#NAME?/#REF!) throw FormulaError, which
    // the lazy mode captures like any other error.
    let arg = rawArg
    if (rawArg.kind === 'name' && mode !== 'lazy') {
      arg = nameToRangeNode(rawArg.name, context)
    }
    if (mode === 'spreadRanges' && arg.kind === 'range') {
      return flattenRange(arg, context)
    }
    if (mode === 'rangeAware' && arg.kind === 'range') {
      return rangeTo2D(arg, context)
    }
    if (mode === 'lazy') {
      // Error-capturing evaluation: a thrown FormulaError becomes an error
      // CellValue the impl can inspect instead of short-circuiting the whole
      // call. Used by IFERROR.
      try {
        const lazyArg = arg.kind === 'name' ? nameToRangeNode(arg.name, context) : arg
        return lazyArg.kind === 'range' ? flattenRange(lazyArg, context) : evalNode(lazyArg, context)
      } catch (err) {
        if (err instanceof FormulaError) {
          return { kind: 'error', code: err.code, detail: err.detail }
        }
        throw err
      }
    }
    return evalNode(arg, context)
  })
}

function nameToRangeNode(name: string, context: EvalContext): Extract<FormulaNode, { kind: 'range' }> {
  const span = context.resolveName?.(name)
  if (span === undefined) throw new FormulaError('#NAME?', `unknown name: ${name}`)
  if (span === null) throw new FormulaError('#REF!', `named range "${name}" refers to deleted cells`)
  assertRangeWithinLimit(span, `named range "${name}"`)
  return {
    kind: 'range',
    sheetName: span.sheetName,
    startRow: span.startRow,
    startColumn: span.startColumn,
    endRow: span.endRow,
    endColumn: span.endColumn,
  }
}

export function rangeTo2D(range: Extract<FormulaNode, { kind: 'range' }>, context: EvalContext): RangeArg {
  const values: CellValue[][] = []
  for (let r = range.startRow; r <= range.endRow; r += 1) {
    const rowValues: CellValue[] = []
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      rowValues.push(context.getCellValue(range.sheetName, r, c))
    }
    values.push(rowValues)
  }
  return {
    kind: 'rangeArg',
    rows: range.endRow - range.startRow + 1,
    columns: range.endColumn - range.startColumn + 1,
    values,
  }
}

export function flattenRange(range: Extract<FormulaNode, { kind: 'range' }>, context: EvalContext): CellValue[] {
  const out: CellValue[] = []
  for (let r = range.startRow; r <= range.endRow; r += 1) {
    for (let c = range.startColumn; c <= range.endColumn; c += 1) {
      out.push(context.getCellValue(range.sheetName, r, c))
    }
  }
  return out
}
