import type { FormulaNode } from './ast.js'
import { MAX_RANGE_CELLS, rangeCellCount } from './limits.js'

export type CellRef = { sheetId: string; row: number; column: number }
export type CellRefKey = string

/**
 * Graph key: `<sheetId>/<row>:<column>`. Sheet ids are host-supplied and may
 * themselves contain `/`, so the parser splits on the LAST slash — the
 * `row:column` tail never contains one.
 */
export function cellRefKey(ref: CellRef): CellRefKey {
  return `${ref.sheetId}/${ref.row}:${ref.column}`
}

export function parseCellRefKey(key: CellRefKey): CellRef {
  const slash = key.lastIndexOf('/')
  const sheetId = key.slice(0, slash)
  const [rowStr, colStr] = key.slice(slash + 1).split(':')
  return { sheetId, row: Number.parseInt(rowStr, 10), column: Number.parseInt(colStr, 10) }
}

/**
 * Walk a parsed formula AST collecting every cell coordinate it depends on.
 * References without a sheet qualifier are pinned to `defaultSheetId`.
 * References to a sheet name that doesn't resolve are skipped — the formula
 * will yield #REF! at evaluation time; we don't carry a broken edge.
 */
export function extractReferences(
  ast: FormulaNode,
  defaultSheetId: string,
  resolveSheetName: (name: string) => string | null,
  resolveNamedRange?: (
    name: string,
  ) => { sheetId: string; startRow: number; endRow: number; startColumn: number; endColumn: number } | null,
): CellRef[] {
  const out: CellRef[] = []
  const visit = (node: FormulaNode): void => {
    switch (node.kind) {
      case 'name': {
        // Named ref: expand to the underlying cells. Unknown, #REF!-nulled
        // and over-limit names contribute no edges — evaluation surfaces the
        // error.
        const span = resolveNamedRange?.(node.name)
        if (!span || rangeCellCount(span) > MAX_RANGE_CELLS) return
        for (let r = span.startRow; r <= span.endRow; r += 1) {
          for (let c = span.startColumn; c <= span.endColumn; c += 1) {
            out.push({ sheetId: span.sheetId, row: r, column: c })
          }
        }
        return
      }
      case 'reference': {
        const sid = node.sheetName ? resolveSheetName(node.sheetName) : defaultSheetId
        if (sid) out.push({ sheetId: sid, row: node.row, column: node.column })
        return
      }
      case 'range': {
        const sid = node.sheetName ? resolveSheetName(node.sheetName) : defaultSheetId
        if (!sid) return
        for (let r = node.startRow; r <= node.endRow; r += 1) {
          for (let c = node.startColumn; c <= node.endColumn; c += 1) {
            out.push({ sheetId: sid, row: r, column: c })
          }
        }
        return
      }
      case 'binary':
        visit(node.left)
        visit(node.right)
        return
      case 'unary':
        visit(node.operand)
        return
      case 'call':
        for (const arg of node.args) visit(arg)
        return
      case 'literal':
      case 'error':
        return
    }
  }
  visit(ast)
  return out
}

/**
 * Bi-directional dependency graph between cells.
 *
 * - `precedents.get(dependent)` = set of cells the dependent reads.
 * - `dependents.get(precedent)` = set of cells that depend on the precedent.
 * - `formulas.get(key)` = the formula entry that produces a dependent cell.
 *
 * Data-only cells (no formula) appear in `dependents` (as precedents) but
 * never in `precedents` or `formulas`.
 */
export class DependencyGraph {
  private dependents = new Map<CellRefKey, Set<CellRefKey>>()
  private precedents = new Map<CellRefKey, Set<CellRefKey>>()
  private formulas = new Map<CellRefKey, { ref: CellRef; rawFormula: string }>()

  setFormula(ref: CellRef, rawFormula: string, dependencies: CellRef[]): void {
    const key = cellRefKey(ref)
    this.clearEdges(key)
    this.formulas.set(key, { ref, rawFormula })
    if (dependencies.length === 0) return
    const precedentKeys = new Set<CellRefKey>()
    for (const dep of dependencies) {
      const depKey = cellRefKey(dep)
      precedentKeys.add(depKey)
      let dependentsSet = this.dependents.get(depKey)
      if (!dependentsSet) {
        dependentsSet = new Set()
        this.dependents.set(depKey, dependentsSet)
      }
      dependentsSet.add(key)
    }
    this.precedents.set(key, precedentKeys)
  }

  clearFormula(ref: CellRef): void {
    const key = cellRefKey(ref)
    this.clearEdges(key)
    this.formulas.delete(key)
  }

  hasFormula(ref: CellRef): boolean {
    return this.formulas.has(cellRefKey(ref))
  }

  getFormula(ref: CellRef): { rawFormula: string; precedents: CellRef[] } | null {
    const key = cellRefKey(ref)
    const entry = this.formulas.get(key)
    if (!entry) return null
    const precs = this.precedents.get(key)
    return {
      rawFormula: entry.rawFormula,
      precedents: precs ? Array.from(precs).map(parseCellRefKey) : [],
    }
  }

  getDirectDependents(ref: CellRef): CellRef[] {
    const set = this.dependents.get(cellRefKey(ref))
    if (!set) return []
    return Array.from(set).map(parseCellRefKey)
  }

  /**
   * Drop every formula whose sheet is `sheetId` and every edge pointing
   * into that sheet. Returns the formulas on *other* sheets that lost a
   * precedent — those cells need re-evaluation (typically yielding #REF!).
   */
  removeSheet(sheetId: string): CellRef[] {
    const formulaKeysToRemove: CellRefKey[] = []
    for (const key of this.formulas.keys()) {
      if (parseCellRefKey(key).sheetId === sheetId) formulaKeysToRemove.push(key)
    }
    for (const key of formulaKeysToRemove) {
      this.clearEdges(key)
      this.formulas.delete(key)
    }

    const orphanedKeys = new Set<CellRefKey>()
    const dependentKeysToVisit = Array.from(this.dependents.keys())
    for (const precKey of dependentKeysToVisit) {
      if (parseCellRefKey(precKey).sheetId !== sheetId) continue
      const depSet = this.dependents.get(precKey)
      if (!depSet) continue
      for (const depKey of depSet) {
        orphanedKeys.add(depKey)
        const set = this.precedents.get(depKey)
        if (set) {
          set.delete(precKey)
          if (set.size === 0) this.precedents.delete(depKey)
        }
      }
      this.dependents.delete(precKey)
    }
    return Array.from(orphanedKeys).map(parseCellRefKey)
  }

  allFormulas(): Array<{ ref: CellRef; rawFormula: string }> {
    return Array.from(this.formulas.values()).map((entry) => ({
      ref: entry.ref,
      rawFormula: entry.rawFormula,
    }))
  }

  size(): number {
    return this.formulas.size
  }

  private clearEdges(key: CellRefKey): void {
    const prev = this.precedents.get(key)
    if (!prev) return
    for (const precKey of prev) {
      const set = this.dependents.get(precKey)
      if (set) {
        set.delete(key)
        if (set.size === 0) this.dependents.delete(precKey)
      }
    }
    this.precedents.delete(key)
  }
}

/**
 * Walk the dependent closure forward from `roots`, then DFS the resulting
 * formula subgraph in postorder. Returns:
 *
 * - `order`: formula cells in topological order (precedents before
 *   dependents). Cells caught in a cycle are still included so callers can
 *   write `#CYCLE!` into them.
 * - `cycles`: the set of cell-ref keys involved in any circular path.
 *
 * `roots` are precedents (data cells whose change should re-trigger their
 * dependents). They are NOT themselves included in `order`.
 *
 * `extraSeeds` are formula cells that themselves need re-evaluation (e.g.
 * orphaned formulas after DELETE_SHEET). They ARE included in `order`
 * along with their dependent closure.
 */
export function collectRecalcOrder(
  graph: DependencyGraph,
  roots: CellRef[],
  extraSeeds: CellRef[] = [],
): { order: CellRef[]; cycles: Set<CellRefKey> } {
  const reachableKeys = new Set<CellRefKey>()
  const expandStack: CellRef[] = []
  for (const root of roots) {
    for (const dep of graph.getDirectDependents(root)) expandStack.push(dep)
  }
  for (const seed of extraSeeds) expandStack.push(seed)
  while (expandStack.length > 0) {
    const next = expandStack.pop() as CellRef
    const key = cellRefKey(next)
    if (reachableKeys.has(key)) continue
    reachableKeys.add(key)
    for (const dep of graph.getDirectDependents(next)) expandStack.push(dep)
  }

  if (reachableKeys.size === 0) {
    return { order: [], cycles: new Set() }
  }

  const WHITE = 0
  const GRAY = 1
  const BLACK = 2
  const color = new Map<CellRefKey, number>()
  for (const key of reachableKeys) color.set(key, WHITE)

  type Frame = { key: CellRefKey; ref: CellRef; deps: CellRef[]; nextIdx: number }
  const stack: Frame[] = []
  const orderKeys: CellRefKey[] = []
  const cycles = new Set<CellRefKey>()

  const pushFrame = (ref: CellRef): void => {
    const key = cellRefKey(ref)
    color.set(key, GRAY)
    const formula = graph.getFormula(ref)
    const deps = formula ? formula.precedents.filter((d) => reachableKeys.has(cellRefKey(d))) : []
    stack.push({ key, ref, deps, nextIdx: 0 })
  }

  for (const startKey of reachableKeys) {
    if (color.get(startKey) !== WHITE) continue
    pushFrame(parseCellRefKey(startKey))
    while (stack.length > 0) {
      const frame = stack[stack.length - 1]
      if (frame.nextIdx < frame.deps.length) {
        const next = frame.deps[frame.nextIdx]
        frame.nextIdx += 1
        const nextKey = cellRefKey(next)
        const nextColor = color.get(nextKey)
        if (nextColor === GRAY) {
          cycles.add(nextKey)
          for (let i = stack.length - 1; i >= 0; i -= 1) {
            cycles.add(stack[i].key)
            if (stack[i].key === nextKey) break
          }
          continue
        }
        if (nextColor === BLACK || nextColor === undefined) continue
        pushFrame(next)
      } else {
        color.set(frame.key, BLACK)
        orderKeys.push(frame.key)
        stack.pop()
      }
    }
  }

  return { order: orderKeys.map(parseCellRefKey), cycles }
}
