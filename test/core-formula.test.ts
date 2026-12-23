/**
 * Formula lexer / parser / evaluator / function registry tests.
 */

import { describe, expect, it } from 'vitest'
import { tokenise } from '../src/core/formula/lexer.js'
import { parse } from '../src/core/formula/parser.js'
import { evaluate } from '../src/core/formula/evaluator.js'
import { FUNCTION_NAMES } from '../src/core/formula/functions.js'
import type { CellValue } from '../src/core/workbook.js'

type GridCell = [number, number, CellValue]

function makeContext(cells: GridCell[]) {
  const map = new Map<string, CellValue>()
  for (const [row, col, value] of cells) map.set(`${row}:${col}`, value)
  return {
    getCellValue: (_sheet: string | null, row: number, column: number): CellValue =>
      map.get(`${row}:${column}`) ?? { kind: 'blank' },
    now: () => new Date('2026-06-07T12:34:56.000Z'),
  }
}

function evalExpr(input: string, cells: GridCell[] = []): CellValue {
  const ast = parse(input)
  return evaluate(ast, makeContext(cells))
}

describe('formula lexer', () => {
  it('tokenises a leading "=" as no token', () => {
    const tokens = tokenise('=1+2').map((t) => t.kind)
    expect(tokens).toEqual(['NUMBER', 'PLUS', 'NUMBER', 'EOF'])
  })

  it('handles numbers with decimals and exponents', () => {
    const tokens = tokenise('3.14e-2 + .5')
    expect(tokens[0]).toMatchObject({ kind: 'NUMBER', value: 3.14e-2 })
    expect(tokens[2]).toMatchObject({ kind: 'NUMBER', value: 0.5 })
  })

  it('handles strings with "" escape', () => {
    const tokens = tokenise('"hello ""world"""')
    expect(tokens[0]).toMatchObject({ kind: 'STRING', value: 'hello "world"' })
  })

  it('recognises booleans, comparison operators, range refs', () => {
    expect(tokenise('TRUE').map((t) => t.kind)).toEqual(['BOOL', 'EOF'])
    expect(tokenise('A1:B2').map((t) => t.kind)).toEqual(['REF', 'COLON', 'REF', 'EOF'])
    expect(tokenise('A1 >= B2').map((t) => t.kind)).toEqual(['REF', 'GE', 'REF', 'EOF'])
    expect(tokenise('A1 <> B2').map((t) => t.kind)).toEqual(['REF', 'NE', 'REF', 'EOF'])
  })

  it('recognises cross-sheet refs with quoted names', () => {
    const tokens = tokenise("'Sheet name'!A1")
    expect(tokens[0]).toMatchObject({ kind: 'REF', text: "'Sheet name'!A1" })
  })

  it('recognises error literals', () => {
    const tokens = tokenise('#DIV/0!')
    expect(tokens[0]).toMatchObject({ kind: 'ERROR', code: '#DIV/0!' })
  })
})

describe('formula parser — AST shape', () => {
  it('parses an arithmetic expression with correct precedence', () => {
    const ast = parse('1 + 2 * 3')
    expect(ast).toEqual({
      kind: 'binary',
      op: 'add',
      left: { kind: 'literal', literal: { kind: 'number', value: 1 } },
      right: {
        kind: 'binary',
        op: 'mul',
        left: { kind: 'literal', literal: { kind: 'number', value: 2 } },
        right: { kind: 'literal', literal: { kind: 'number', value: 3 } },
      },
    })
  })

  it('parses exponent as right-associative', () => {
    const ast = parse('2^3^2')
    // 2^(3^2) = 512, not (2^3)^2 = 64
    expect(evaluate(ast, makeContext([]))).toEqual({ kind: 'number', value: 512 })
  })

  it('parses unary negation', () => {
    expect(evalExpr('-5')).toEqual({ kind: 'number', value: -5 })
    expect(evalExpr('-(-5)')).toEqual({ kind: 'number', value: 5 })
  })

  it('parses a function call with multiple arguments', () => {
    const ast = parse('SUM(1, 2, 3)')
    expect(ast).toEqual({
      kind: 'call',
      name: 'SUM',
      args: [
        { kind: 'literal', literal: { kind: 'number', value: 1 } },
        { kind: 'literal', literal: { kind: 'number', value: 2 } },
        { kind: 'literal', literal: { kind: 'number', value: 3 } },
      ],
    })
  })

  it('parses a range reference', () => {
    const ast = parse('A1:B3')
    expect(ast).toMatchObject({
      kind: 'range',
      startRow: 0,
      startColumn: 0,
      endRow: 2,
      endColumn: 1,
    })
  })

  it('normalises a range when end is up-and-left of start', () => {
    const ast = parse('C3:A1') as Extract<ReturnType<typeof parse>, { kind: 'range' }>
    expect(ast.startRow).toBe(0)
    expect(ast.startColumn).toBe(0)
    expect(ast.endRow).toBe(2)
    expect(ast.endColumn).toBe(2)
  })

  it('rejects trailing tokens', () => {
    expect(() => parse('1 + 2 3')).toThrow()
  })

  it('parses a bare identifier as a named-range node', () => {
    const ast = parse('foo')
    expect(ast).toEqual({ kind: 'name', name: 'foo' })
  })
})

describe('formula evaluator — arithmetic + coercion', () => {
  it('evaluates literals', () => {
    expect(evalExpr('42')).toEqual({ kind: 'number', value: 42 })
    expect(evalExpr('"hi"')).toEqual({ kind: 'string', value: 'hi' })
    expect(evalExpr('TRUE')).toEqual({ kind: 'boolean', value: true })
  })

  it('evaluates arithmetic with precedence', () => {
    expect(evalExpr('1 + 2 * 3')).toEqual({ kind: 'number', value: 7 })
    expect(evalExpr('(1 + 2) * 3')).toEqual({ kind: 'number', value: 9 })
    expect(evalExpr('10 / 4')).toEqual({ kind: 'number', value: 2.5 })
  })

  it('returns #DIV/0! on division by zero', () => {
    expect(evalExpr('1/0')).toEqual({ kind: 'error', code: '#DIV/0!', detail: 'division by zero' })
  })

  it('returns #VALUE! when coercing a non-numeric string', () => {
    expect(evalExpr('"abc" + 1')).toMatchObject({ kind: 'error', code: '#VALUE!' })
  })

  it('coerces boolean to number in arithmetic', () => {
    expect(evalExpr('TRUE + 1')).toEqual({ kind: 'number', value: 2 })
    expect(evalExpr('FALSE + 5')).toEqual({ kind: 'number', value: 5 })
  })

  it('concatenates strings with &', () => {
    expect(evalExpr('"foo" & "bar"')).toEqual({ kind: 'string', value: 'foobar' })
    expect(evalExpr('1 & 2')).toEqual({ kind: 'string', value: '12' })
  })

  it('evaluates comparison operators', () => {
    expect(evalExpr('1 = 1')).toEqual({ kind: 'boolean', value: true })
    expect(evalExpr('1 <> 2')).toEqual({ kind: 'boolean', value: true })
    expect(evalExpr('1 < 2')).toEqual({ kind: 'boolean', value: true })
    expect(evalExpr('2 >= 2')).toEqual({ kind: 'boolean', value: true })
    expect(evalExpr('"a" < "b"')).toEqual({ kind: 'boolean', value: true })
  })

  it('postfix % divides by 100', () => {
    expect(evalExpr('50%')).toEqual({ kind: 'number', value: 0.5 })
  })

  it('propagates an error from a reference', () => {
    const result = evalExpr('A1 + 1', [[0, 0, { kind: 'error', code: '#REF!' }]])
    expect(result).toEqual({ kind: 'error', code: '#REF!', detail: undefined })
  })
})

describe('formula evaluator — references and ranges', () => {
  it('resolves a single cell reference', () => {
    expect(
      evalExpr('A1 + B1', [
        [0, 0, { kind: 'number', value: 5 }],
        [0, 1, { kind: 'number', value: 7 }],
      ]),
    ).toEqual({ kind: 'number', value: 12 })
  })

  it('resolves a range and sums it', () => {
    const cells: GridCell[] = [
      [0, 0, { kind: 'number', value: 1 }],
      [1, 0, { kind: 'number', value: 2 }],
      [2, 0, { kind: 'number', value: 3 }],
    ]
    expect(evalExpr('SUM(A1:A3)', cells)).toEqual({ kind: 'number', value: 6 })
  })

  it('treats blanks in a range as 0', () => {
    const cells: GridCell[] = [
      [0, 0, { kind: 'number', value: 10 }],
      // A2 blank
      [2, 0, { kind: 'number', value: 5 }],
    ]
    expect(evalExpr('SUM(A1:A3)', cells)).toEqual({ kind: 'number', value: 15 })
  })
})

describe('core function registry', () => {
  it('registers all 16 core functions', () => {
    expect(FUNCTION_NAMES).toEqual(
      expect.arrayContaining([
        'SUM',
        'AVERAGE',
        'MIN',
        'MAX',
        'COUNT',
        'COUNTA',
        'IF',
        'AND',
        'OR',
        'NOT',
        'ROUND',
        'ABS',
        'LEN',
        'CONCAT',
        'TODAY',
        'NOW',
      ]),
    )
  })

  it('SUM/AVERAGE/MIN/MAX over a range', () => {
    const cells: GridCell[] = [
      [0, 0, { kind: 'number', value: 1 }],
      [0, 1, { kind: 'number', value: 2 }],
      [0, 2, { kind: 'number', value: 3 }],
      [0, 3, { kind: 'number', value: 4 }],
    ]
    expect(evalExpr('SUM(A1:D1)', cells)).toEqual({ kind: 'number', value: 10 })
    expect(evalExpr('AVERAGE(A1:D1)', cells)).toEqual({ kind: 'number', value: 2.5 })
    expect(evalExpr('MIN(A1:D1)', cells)).toEqual({ kind: 'number', value: 1 })
    expect(evalExpr('MAX(A1:D1)', cells)).toEqual({ kind: 'number', value: 4 })
  })

  it('AVERAGE of an empty range returns #DIV/0!', () => {
    expect(evalExpr('AVERAGE(A1:A3)')).toMatchObject({ kind: 'error', code: '#DIV/0!' })
  })

  it('COUNT counts only numeric values; COUNTA counts non-blank', () => {
    const cells: GridCell[] = [
      [0, 0, { kind: 'number', value: 1 }],
      [0, 1, { kind: 'string', value: 'hello' }],
      [0, 2, { kind: 'string', value: '42' }],
      [0, 3, { kind: 'blank' }],
    ]
    expect(evalExpr('COUNT(A1:D1)', cells)).toEqual({ kind: 'number', value: 2 })
    expect(evalExpr('COUNTA(A1:D1)', cells)).toEqual({ kind: 'number', value: 3 })
  })

  it('IF picks the truthy branch', () => {
    expect(evalExpr('IF(1=1, "yes", "no")')).toEqual({ kind: 'string', value: 'yes' })
    expect(evalExpr('IF(1=0, "yes", "no")')).toEqual({ kind: 'string', value: 'no' })
  })

  it('AND / OR / NOT logic', () => {
    expect(evalExpr('AND(TRUE, TRUE, TRUE)')).toEqual({ kind: 'boolean', value: true })
    expect(evalExpr('AND(TRUE, FALSE, TRUE)')).toEqual({ kind: 'boolean', value: false })
    expect(evalExpr('OR(FALSE, FALSE, TRUE)')).toEqual({ kind: 'boolean', value: true })
    expect(evalExpr('OR(FALSE, FALSE, FALSE)')).toEqual({ kind: 'boolean', value: false })
    expect(evalExpr('NOT(TRUE)')).toEqual({ kind: 'boolean', value: false })
  })

  it('ROUND with optional digits', () => {
    expect(evalExpr('ROUND(3.14159, 2)')).toEqual({ kind: 'number', value: 3.14 })
    expect(evalExpr('ROUND(3.7)')).toEqual({ kind: 'number', value: 4 })
  })

  it('ABS, LEN, CONCAT', () => {
    expect(evalExpr('ABS(-5)')).toEqual({ kind: 'number', value: 5 })
    expect(evalExpr('LEN("hello")')).toEqual({ kind: 'number', value: 5 })
    expect(evalExpr('CONCAT("a", "b", "c")')).toEqual({ kind: 'string', value: 'abc' })
  })

  it('TODAY and NOW use injected clock', () => {
    expect(evalExpr('TODAY()')).toEqual({ kind: 'string', value: '2026-06-07' })
    expect(evalExpr('NOW()')).toEqual({ kind: 'string', value: '2026-06-07T12:34:56.000Z' })
  })

  it('unknown function returns #NAME?', () => {
    expect(evalExpr('FOOBAR(1)')).toEqual({ kind: 'error', code: '#NAME?', detail: 'unknown function: FOOBAR' })
  })

  it('IF wrong arity returns #VALUE!', () => {
    expect(evalExpr('IF(TRUE)')).toMatchObject({ kind: 'error', code: '#VALUE!' })
    expect(evalExpr('IF(TRUE, 1, 2, 3)')).toMatchObject({ kind: 'error', code: '#VALUE!' })
  })

  it('SUM of TRUE/FALSE coerces booleans to 1/0', () => {
    expect(evalExpr('SUM(TRUE, FALSE, 5)')).toEqual({ kind: 'number', value: 6 })
  })
})
