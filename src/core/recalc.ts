import type { CellValue, Workbook } from './workbook.js'
import { getCell, setCell } from './workbook.js'
import { applyOperation, type AppendResult, type Operation } from './operation.js'
import type { FormulaNode } from './formula/ast.js'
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

export type RecalcUpdate = {
  ref: CellRef
  before: CellValue
  after: CellValue
  isCycle: boolean
}

export type ParseFormulaFn = (raw: string) => FormulaNode

export type RecalcContext = {
  graph: DependencyGraph
  parseFormula: ParseFormulaFn
  now?: () => Date
}

export type ApplyWithRecalcResult = {
  applied: AppendResult
  recalculated: RecalcUpdate[]
}

/**
 * Evaluate the formula stored on each cell in `order`, writing the new
 * computed value back into the workbook. Cells in `cycles` get `#CYCLE!`
 * instead of an evaluated value.
 *
 * `changed` = data-cell precedents whose change should trigger their
 * dependents to recalc.
 * `extraSeeds` = formula cells that themselves need re-evaluation (e.g.
 * orphans after DELETE_SHEET). They are included in the recalc order along
 * with their dependent closure.
 */
export function recomputeAffectedCells(
  workbook: Workbook,
  graph: DependencyGraph,
  changed: CellRef[],
  parseFormula: ParseFormulaFn,
  options?: { now?: () => Date; updatedAt?: string; extraSeeds?: CellRef[] },
): RecalcUpdate[] {
  const { order, cycles } = collectRecalcOrder(graph, changed, options?.extraSeeds ?? [])
  if (order.length === 0) return []

  const updatedAt = options?.updatedAt ?? (options?.now ? options.now().toISOString() : new Date().toISOString())
  const updates: RecalcUpdate[] = []

  for (const ref of order) {
    const sheet = workbook.sheets.find((s) => s.id === ref.sheetId)
    if (!sheet) continue
    const existing = getCell(sheet, { row: ref.row, column: ref.column })
    if (!existing || !existing.formula) continue
    const before = existing.computedValue
    const isCycle = cycles.has(cellRefKey(ref))
    let after: CellValue
    if (isCycle) {
      after = { kind: 'error', code: '#CYCLE!' }
    } else {
      after = evaluateFormulaInWorkbook(workbook, sheet.id, existing.formula, parseFormula, options?.now)
    }
    setCell(sheet, { row: ref.row, column: ref.column }, withComputedValue(existing, after, updatedAt))
    updates.push({ ref, before, after, isCycle })
  }
  return updates
}

/**
 * Wrap `applyOperation` with dependency-graph maintenance + targeted recalc.
 * Returns the underlying apply result plus the list of cells the recalc
 * touched (in evaluation order). For SET_NAMED_RANGE and RESTORE_SNAPSHOT
 * it replaces `ctx.graph` with a graph rebuilt from the workbook, so keep
 * reading the graph from `ctx`.
 *
 * @deprecated `applyOperation` already re-evaluates every formula for value
 * and structural ops and returns the changed refs in
 * `AppendResult.recalculatedRefs`; this second, targeted pass repeats that
 * work. Call `applyOperation` directly. Kept for hosts written against the
 * earlier API; it will be removed in the next major version.
 */
export function applyOperationWithRecalc(workbook: Workbook, op: Operation, ctx: RecalcContext): ApplyWithRecalcResult {
  const applied = applyOperation(workbook, op)
  const changed: CellRef[] = []
  const extraSeeds: CellRef[] = []
  const resolveSheetName = sheetIdResolver(workbook)

  switch (op.operationType) {
    case 'SET_CELL_VALUE': {
      const ref: CellRef = {
        sheetId: op.payload.sheetId,
        row: op.payload.address.row,
        column: op.payload.address.column,
      }
      updateGraphForCell(
        ctx.graph,
        ctx.parseFormula,
        ref,
        op.payload.formula,
        resolveSheetName,
        namedRangeDependencyResolver(workbook),
      )
      changed.push(ref)
      break
    }
    case 'CLEAR_CELL': {
      const ref: CellRef = {
        sheetId: op.payload.sheetId,
        row: op.payload.address.row,
        column: op.payload.address.column,
      }
      ctx.graph.clearFormula(ref)
      changed.push(ref)
      break
    }
    case 'PASTE_RANGE': {
      for (const entry of op.payload.cells) {
        const ref: CellRef = {
          sheetId: op.payload.sheetId,
          row: op.payload.targetRow + entry.row,
          column: op.payload.targetColumn + entry.column,
        }
        updateGraphForCell(
          ctx.graph,
          ctx.parseFormula,
          ref,
          entry.cell.formula,
          resolveSheetName,
          namedRangeDependencyResolver(workbook),
        )
        changed.push(ref)
      }
      break
    }
    case 'CLEAR_RANGE': {
      for (let r = op.payload.startRow; r <= op.payload.endRow; r += 1) {
        for (let c = op.payload.startColumn; c <= op.payload.endColumn; c += 1) {
          const ref: CellRef = { sheetId: op.payload.sheetId, row: r, column: c }
          ctx.graph.clearFormula(ref)
          changed.push(ref)
        }
      }
      break
    }
    case 'DELETE_SHEET': {
      const orphaned = ctx.graph.removeSheet(op.payload.sheetId)
      for (const orphan of orphaned) extraSeeds.push(orphan)
      break
    }
    case 'SET_NAMED_RANGE': {
      // The name's meaning changed: every formula referencing it carries new
      // dependency edges. Rebuild the graph and seed every formula cell —
      // mirrors core apply's full recalc for this op.
      ctx.graph = buildDependencyGraph(workbook, ctx.parseFormula)
      for (const entry of ctx.graph.allFormulas()) extraSeeds.push(entry.ref)
      break
    }
    case 'RESTORE_SNAPSHOT': {
      // The snapshot replaced the workbook wholesale, so the prior graph is
      // stale: hand back one rebuilt from the restored workbook. No recalc
      // runs here — the snapshot carries the computed values it was taken
      // with, and there are no changed roots to walk.
      ctx.graph = buildDependencyGraph(workbook, ctx.parseFormula)
      break
    }
    default:
      break
  }

  if (changed.length === 0 && extraSeeds.length === 0) return { applied, recalculated: [] }
  const recalculated = recomputeAffectedCells(workbook, ctx.graph, changed, ctx.parseFormula, {
    now: ctx.now,
    extraSeeds,
  })
  return { applied, recalculated }
}

/**
 * Build a fresh dependency graph by walking every formula cell in the
 * workbook. Used after a workbook load or snapshot restore. Malformed
 * formulas are silently dropped — their cells keep whatever computedValue
 * was stored alongside the formula.
 */
export function buildDependencyGraph(workbook: Workbook, parseFormula: ParseFormulaFn): DependencyGraph {
  const graph = new DependencyGraph()
  return populateGraphFromWorkbook(graph, workbook, parseFormula)
}

function populateGraphFromWorkbook(
  graph: DependencyGraph,
  workbook: Workbook,
  parseFormula: ParseFormulaFn,
): DependencyGraph {
  const resolveSheetName = sheetIdResolver(workbook)
  for (const sheet of workbook.sheets) {
    for (const [key, cell] of sheet.cells) {
      if (!cell.formula) continue
      const [rowStr, colStr] = key.split(':')
      const ref: CellRef = {
        sheetId: sheet.id,
        row: Number.parseInt(rowStr, 10),
        column: Number.parseInt(colStr, 10),
      }
      updateGraphForCell(
        graph,
        parseFormula,
        ref,
        cell.formula,
        resolveSheetName,
        namedRangeDependencyResolver(workbook),
      )
    }
  }
  return graph
}

function updateGraphForCell(
  graph: DependencyGraph,
  parseFormula: ParseFormulaFn,
  ref: CellRef,
  formula: string | null,
  resolveSheetName: (name: string) => string | null,
  resolveNamedRange?: (
    name: string,
  ) => { sheetId: string; startRow: number; endRow: number; startColumn: number; endColumn: number } | null,
): void {
  if (!formula) {
    graph.clearFormula(ref)
    return
  }
  try {
    const ast = parseFormula(formula)
    const deps = extractReferences(ast, ref.sheetId, resolveSheetName, resolveNamedRange)
    graph.setFormula(ref, formula, deps)
  } catch {
    // Malformed formula — drop the graph entry. Re-evaluation will yield an
    // error value via the eval path.
    graph.clearFormula(ref)
  }
}
