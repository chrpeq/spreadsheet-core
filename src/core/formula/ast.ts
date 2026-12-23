import type { CellErrorCode } from '../workbook.js'

export type FormulaLiteral =
  { kind: 'number'; value: number } | { kind: 'string'; value: string } | { kind: 'boolean'; value: boolean }

export type FormulaReference = {
  kind: 'reference'
  sheetName: string | null
  row: number
  column: number
}

export type FormulaRange = {
  kind: 'range'
  sheetName: string | null
  startRow: number
  startColumn: number
  endRow: number
  endColumn: number
}

export type FormulaFunctionCall = {
  kind: 'call'
  name: string
  args: FormulaNode[]
}

export type FormulaBinaryOp = {
  kind: 'binary'
  op: 'add' | 'sub' | 'mul' | 'div' | 'pow' | 'concat' | 'eq' | 'ne' | 'lt' | 'le' | 'gt' | 'ge'
  left: FormulaNode
  right: FormulaNode
}

export type FormulaUnaryOp = {
  kind: 'unary'
  op: 'neg' | 'plus' | 'percent'
  operand: FormulaNode
}

/** Named-range reference. Resolved at evaluation time. */
export type FormulaName = {
  kind: 'name'
  name: string
}

export type FormulaErrorNode = {
  kind: 'error'
  code: CellErrorCode
}

export type FormulaNode =
  | { kind: 'literal'; literal: FormulaLiteral }
  | FormulaReference
  | FormulaRange
  | FormulaFunctionCall
  | FormulaName
  | FormulaBinaryOp
  | FormulaUnaryOp
  | FormulaErrorNode
