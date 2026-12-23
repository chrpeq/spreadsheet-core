import type { CellValue, Workbook } from './workbook.js'
import { getCell, setCell } from './workbook.js'
import { parse } from './formula/parser.js'
import {
  cellRefKey,
  collectRecalcOrder,
  DependencyGraph,
  extractReferences,
  type CellRef,
} from './formula/dependency.js'
import {
  evaluateFormulaInWorkbook,
  namedRangeDependencyResolver,
  sheetIdResolver,
  withComputedValue,
} from './workbook-eval.js'

/**
 * Module-level AST cache: formula text → parsed node. Parsing is pure, so
 * the cache is safe across workbooks; it makes per-op full recalc (value
 * ops recalc inside core apply) cheap on repeat evaluations. Bounded
 * to keep memory flat on hostile inputs.
 */
const PARSE_CACHE = new Map<string, ReturnType<typeof parse>>()
const PARSE_CACHE_MAX = 10_000

function parseCached(formula: string): ReturnType<typeof parse> {
  const hit = PARSE_CACHE.get(formula)
  if (hit) return hit
  const ast = parse(formula)
  if (PARSE_CACHE.size >= PARSE_CACHE_MAX) PARSE_CACHE.clear()
  PARSE_CACHE.set(formula, ast)
  return ast
}

/**
 * Full-workbook formula recalculation. Value ops run it too, so apply never
 * trusts an op's computed value — payload `computedValue` is advisory for
 * formula cells.
 *
 * Structural ops (insert/delete row/column) rewrite formula TEXT — without
 * recalculation the stored computed/display values go stale (a formula
 * rewritten to `=#REF!+1` would keep displaying its old number). This module
 * re-evaluates every formula cell in dependency order after such ops.
 *
 * Determinism: callers pass the op's `createdAt` as the clock, so volatile
 * functions (TODAY/NOW) evaluate identically on replay. This module imports
 * only the workbook model and formula engine — it must NOT import
 * operation.ts (recalc layering: operation → full-recalc → formula).
 *
 * Returns the refs whose computed value actually changed, so a host that
 * stores cells separately can persist exactly those dependents.
 */
export function recalculateAllFormulas(workbook: Workbook, updatedAtIso: string): CellRef[] {
  const graph = new DependencyGraph()
  const formulaRefs: CellRef[] = []
  const resolveSheetName = sheetIdResolver(workbook)
  // Named refs contribute dependency edges in sheet-ID space.
  const resolveNamedRange = namedRangeDependencyResolver(workbook)

  for (const sheet of workbook.sheets) {
    for (const [key, cell] of sheet.cells.entries()) {
      if (!cell.formula) continue
      const [rowStr, colStr] = key.split(':')
      const ref: CellRef = { sheetId: sheet.id, row: Number(rowStr), column: Number(colStr) }
      formulaRefs.push(ref)
      try {
        const ast = parseCached(cell.formula)
        graph.setFormula(ref, cell.formula, extractReferences(ast, sheet.id, resolveSheetName, resolveNamedRange))
      } catch {
        // Unparseable formulas still get re-evaluated below (→ error value).
        graph.setFormula(ref, cell.formula, [])
      }
    }
  }
  if (formulaRefs.length === 0) return []

  const { order, cycles } = collectRecalcOrder(graph, [], formulaRefs)
  const now = () => new Date(updatedAtIso)
  const changed: CellRef[] = []

  for (const ref of order) {
    const sheet = workbook.sheets.find((s) => s.id === ref.sheetId)
    if (!sheet) continue
    const existing = getCell(sheet, { row: ref.row, column: ref.column })
    if (!existing?.formula) continue
    const after: CellValue = cycles.has(cellRefKey(ref))
      ? { kind: 'error', code: '#CYCLE!' }
      : evaluateFormulaInWorkbook(workbook, ref.sheetId, existing.formula, parseCached, now)
    if (sameValue(existing.computedValue, after)) continue
    setCell(sheet, { row: ref.row, column: ref.column }, withComputedValue(existing, after, updatedAtIso))
    changed.push(ref)
  }
  return changed
}

function sameValue(a: CellValue, b: CellValue): boolean {
  if (a.kind !== b.kind) return false
  switch (a.kind) {
    case 'blank':
      return true
    case 'number':
      return a.value === (b as { value: number }).value
    case 'string':
      return a.value === (b as { value: string }).value
    case 'boolean':
      return a.value === (b as { value: boolean }).value
    case 'error':
      return a.code === (b as { code: string }).code
  }
}
