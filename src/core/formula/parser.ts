import type { Token } from './tokens.js'
import type { FormulaNode } from './ast.js'
import { FormulaError } from './errors.js'
import { tokenise } from './lexer.js'
import { columnLabelToIndex, splitSheetReference } from '../address.js'
import { assertRangeWithinLimit, assertReferenceInGrid } from './limits.js'

type RefParts = {
  sheetName: string | null
  row: number
  column: number
}

const REF_BODY_PATTERN = /^\$?([A-Za-z]+)\$?(\d+)$/

function parseRefBody(body: string, full: string): { row: number; column: number } {
  const m = REF_BODY_PATTERN.exec(body)
  if (!m) throw new FormulaError('#REF!', `invalid reference: ${full}`)
  const column = columnLabelToIndex(m[1])
  const row = Number.parseInt(m[2], 10) - 1
  if (!Number.isInteger(row) || row < 0) {
    throw new FormulaError('#REF!', `invalid reference row: ${full}`)
  }
  assertReferenceInGrid(row, column, full)
  return { row, column }
}

function parseReferenceText(text: string): RefParts {
  const { sheetName, body } = splitSheetReference(text)
  const { row, column } = parseRefBody(body, text)
  return { sheetName, row, column }
}

/**
 * Pratt-style precedence-driven parser for spreadsheet formulas. Precedence
 * climbs from low to high:
 *
 *   1. comparison (=, <>, <, <=, >, >=)
 *   2. concat (&)
 *   3. additive (+, -)
 *   4. multiplicative (*, /)
 *   5. exponent (^) — right-associative
 *   6. unary (-, +, % postfix)
 *   7. primary (literal, ref, range, call, paren)
 */
class Parser {
  private pos = 0
  constructor(private tokens: Token[]) {}

  parseExpression(): FormulaNode {
    const node = this.parseComparison()
    if (this.peek().kind !== 'EOF') {
      throw new FormulaError('#VALUE!', `unexpected token: ${this.peek().kind}`)
    }
    return node
  }

  private parseComparison(): FormulaNode {
    let left = this.parseConcat()
    while (true) {
      const t = this.peek()
      let op: 'eq' | 'ne' | 'lt' | 'le' | 'gt' | 'ge' | null = null
      if (t.kind === 'EQ') op = 'eq'
      else if (t.kind === 'NE') op = 'ne'
      else if (t.kind === 'LT') op = 'lt'
      else if (t.kind === 'LE') op = 'le'
      else if (t.kind === 'GT') op = 'gt'
      else if (t.kind === 'GE') op = 'ge'
      if (op == null) break
      this.advance()
      const right = this.parseConcat()
      left = { kind: 'binary', op, left, right }
    }
    return left
  }

  private parseConcat(): FormulaNode {
    let left = this.parseAdditive()
    while (this.peek().kind === 'AMP') {
      this.advance()
      const right = this.parseAdditive()
      left = { kind: 'binary', op: 'concat', left, right }
    }
    return left
  }

  private parseAdditive(): FormulaNode {
    let left = this.parseMultiplicative()
    while (true) {
      const t = this.peek()
      if (t.kind === 'PLUS') {
        this.advance()
        const right = this.parseMultiplicative()
        left = { kind: 'binary', op: 'add', left, right }
      } else if (t.kind === 'MINUS') {
        this.advance()
        const right = this.parseMultiplicative()
        left = { kind: 'binary', op: 'sub', left, right }
      } else {
        return left
      }
    }
  }

  private parseMultiplicative(): FormulaNode {
    let left = this.parseExponent()
    while (true) {
      const t = this.peek()
      if (t.kind === 'STAR') {
        this.advance()
        const right = this.parseExponent()
        left = { kind: 'binary', op: 'mul', left, right }
      } else if (t.kind === 'SLASH') {
        this.advance()
        const right = this.parseExponent()
        left = { kind: 'binary', op: 'div', left, right }
      } else {
        return left
      }
    }
  }

  private parseExponent(): FormulaNode {
    const left = this.parseUnary()
    if (this.peek().kind === 'CARET') {
      this.advance()
      const right = this.parseExponent()
      return { kind: 'binary', op: 'pow', left, right }
    }
    return left
  }

  private parseUnary(): FormulaNode {
    const t = this.peek()
    if (t.kind === 'MINUS') {
      this.advance()
      const operand = this.parseUnary()
      return { kind: 'unary', op: 'neg', operand }
    }
    if (t.kind === 'PLUS') {
      this.advance()
      const operand = this.parseUnary()
      return { kind: 'unary', op: 'plus', operand }
    }
    return this.parsePostfix(this.parsePrimary())
  }

  private parsePostfix(node: FormulaNode): FormulaNode {
    while (this.peek().kind === 'PERCENT') {
      this.advance()
      node = { kind: 'unary', op: 'percent', operand: node }
    }
    return node
  }

  private parsePrimary(): FormulaNode {
    const t = this.peek()
    switch (t.kind) {
      case 'NUMBER':
        this.advance()
        return { kind: 'literal', literal: { kind: 'number', value: t.value } }
      case 'STRING':
        this.advance()
        return { kind: 'literal', literal: { kind: 'string', value: t.value } }
      case 'BOOL':
        this.advance()
        return { kind: 'literal', literal: { kind: 'boolean', value: t.value } }
      case 'ERROR':
        this.advance()
        return { kind: 'error', code: t.code }
      case 'LPAREN': {
        this.advance()
        const inner = this.parseComparison()
        const close = this.peek()
        if (close.kind !== 'RPAREN') {
          throw new FormulaError('#VALUE!', "expected ')'")
        }
        this.advance()
        return inner
      }
      case 'REF': {
        this.advance()
        const start = parseReferenceText(t.text)
        if (this.peek().kind === 'COLON') {
          this.advance()
          const endTok = this.peek()
          if (endTok.kind !== 'REF') {
            throw new FormulaError('#REF!', 'range missing end reference')
          }
          this.advance()
          const end = parseReferenceText(endTok.text)
          if (end.sheetName !== null && start.sheetName !== null && end.sheetName !== start.sheetName) {
            throw new FormulaError('#REF!', 'range cross-sheet references not supported')
          }
          const range: Extract<FormulaNode, { kind: 'range' }> = {
            kind: 'range',
            sheetName: start.sheetName ?? end.sheetName,
            startRow: Math.min(start.row, end.row),
            startColumn: Math.min(start.column, end.column),
            endRow: Math.max(start.row, end.row),
            endColumn: Math.max(start.column, end.column),
          }
          assertRangeWithinLimit(range, `range ${t.text}:${endTok.text}`)
          return range
        }
        return {
          kind: 'reference',
          sheetName: start.sheetName,
          row: start.row,
          column: start.column,
        }
      }
      case 'IDENT': {
        this.advance()
        if (this.peek().kind !== 'LPAREN') {
          // A bare identifier is a named-range reference. Unknown
          // names still surface #NAME? — at evaluation, where workbook state
          // lives — not at parse.
          return { kind: 'name', name: t.text }
        }
        this.advance()
        const args: FormulaNode[] = []
        if (this.peek().kind !== 'RPAREN') {
          args.push(this.parseComparison())
          while (this.peek().kind === 'COMMA') {
            this.advance()
            args.push(this.parseComparison())
          }
        }
        const closing = this.peek()
        if (closing.kind !== 'RPAREN') {
          throw new FormulaError('#VALUE!', `expected ')' in call to ${t.text}`)
        }
        this.advance()
        return { kind: 'call', name: t.text.toUpperCase(), args }
      }
      default:
        throw new FormulaError('#VALUE!', `unexpected token: ${t.kind}`)
    }
  }

  private peek(): Token {
    return this.tokens[this.pos]
  }

  private advance(): Token {
    const t = this.tokens[this.pos]
    this.pos += 1
    return t
  }
}

export function parse(input: string): FormulaNode {
  const tokens = tokenise(input)
  return new Parser(tokens).parseExpression()
}
