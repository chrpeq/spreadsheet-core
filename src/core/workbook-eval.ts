import type { Cell, CellValue, Workbook } from './workbook.js'
import { deriveDisplayValue, findNamedRange, findSheetByName, getCell, resolveNamedRangeSpan } from './workbook.js'
import type { FormulaNode } from './formula/ast.js'
import { evaluate, type EvalContext } from './formula/evaluator.js'
import { FormulaError } from './formula/errors.js'

/**
 * Evaluation against a live workbook, shared by the full recalculation run
 * inside `applyOperation` (`full-recalc.ts`) and the targeted dependency-graph
 * recalculation (`recalc.ts`).
 */

/** Context in which a formula on `homeSheetId` reads cells and named ranges of `workbook`. */
export function makeEvalContext(workbook: Workbook, homeSheetId: string, now?: () => Date): EvalContext | null {
  const homeSheet = workbook.sheets.find((s) => s.id === homeSheetId)
  if (!homeSheet) return null
  return {
    getCellValue: (sheetName, row, column) => {
      const targetSheet = sheetName ? findSheetByName(workbook, sheetName) : homeSheet
      if (!targetSheet) return { kind: 'error', code: '#REF!' }
      return getCell(targetSheet, { row, column })?.computedValue ?? { kind: 'blank' }
    },
    now,
    resolveName: (name) => resolveNamedRangeSpan(workbook, name),
  }
}

/** Parse and evaluate formula text; parse failures and a vanished home sheet become error values. */
export function evaluateFormulaInWorkbook(
  workbook: Workbook,
  homeSheetId: string,
  formulaText: string,
  parseFormula: (text: string) => FormulaNode,
  now?: () => Date,
): CellValue {
  let ast: FormulaNode
  try {
    ast = parseFormula(formulaText)
  } catch (err) {
    if (err instanceof FormulaError) return { kind: 'error', code: err.code, detail: err.detail }
    return { kind: 'error', code: '#VALUE!', detail: err instanceof Error ? err.message : String(err) }
  }
  const ctx = makeEvalContext(workbook, homeSheetId, now)
  if (!ctx) return { kind: 'error', code: '#REF!' }
  return evaluate(ast, ctx)
}

/** Sheet name → id, for dependency extraction. */
export function sheetIdResolver(workbook: Workbook): (name: string) => string | null {
  return (name) => findSheetByName(workbook, name)?.id ?? null
}

/** Named range → its span in sheet-id space, for dependency extraction; null when unknown or deleted. */
export function namedRangeDependencyResolver(
  workbook: Workbook,
): (
  name: string,
) => { sheetId: string; startRow: number; endRow: number; startColumn: number; endColumn: number } | null {
  return (name) => {
    const named = findNamedRange(workbook, name)
    if (!named || named.range === null) return null
    return { sheetId: named.sheetId, ...named.range }
  }
}

/** `cell` with a newly computed value and the fields derived from it. */
export function withComputedValue(cell: Cell, value: CellValue, updatedAt: string): Cell {
  return {
    ...cell,
    computedValue: value,
    displayValue: deriveDisplayValue(value),
    valueType: value.kind,
    error: value.kind === 'error' ? value.code : null,
    updatedAt,
  }
}
