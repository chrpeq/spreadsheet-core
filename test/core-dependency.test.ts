/**
 * Dependency extraction, targeted recalculation, cycle detection.
 *
 * Covers:
 * - extractReferences across each AST shape (literal, ref, range, binary,
 *   unary, call, error).
 * - DependencyGraph set/clear/edge bookkeeping.
 * - DependencyGraph.removeSheet returning orphaned dependents.
 * - collectRecalcOrder topological ordering with single chain, diamond,
 *   self-cycle, and indirect cycle.
 * - recomputeAffectedCells writing #CYCLE! into cycle cells and propagating
 *   normal recalc to dependents.
 * - applyOperationWithRecalc end-to-end: SET_CELL_VALUE on a precedent
 *   updates the formula's dependent; DELETE_SHEET turns cross-sheet
 *   formulas into #REF!.
 */

import { describe, expect, it } from 'vitest'
import { parse } from '../src/core/formula/parser.js'
import {
  cellRefKey,
  collectRecalcOrder,
  DependencyGraph,
  extractReferences,
  type CellRef,
} from '../src/core/formula/dependency.js'
import { applyOperationWithRecalc, buildDependencyGraph, recomputeAffectedCells } from '../src/core/recalc.js'
import { createWorkbook, getCell, setCell, type Workbook } from '../src/core/workbook.js'
import { applyOperation, type Operation } from '../src/core/operation.js'

function makeWorkbook(): Workbook {
  return createWorkbook({
    id: 'wb-1',
    name: 'Test',
    createdAt: '2026-06-07T00:00:00.000Z',
    initialSheetId: 'sheet-1',
    initialSheetName: 'Sheet1',
  })
}

function ref(sheetId: string, row: number, column: number): CellRef {
  return { sheetId, row, column }
}

function writeRawCell(workbook: Workbook, address: { row: number; column: number }, value: number): void {
  const sheet = workbook.sheets[0]
  setCell(sheet, address, {
    rawValue: String(value),
    formula: null,
    computedValue: { kind: 'number', value },
    displayValue: String(value),
    valueType: 'number',
    styleId: null,
    style: null,
    numberFormat: null,
    error: null,
    updatedAt: '2026-06-07T00:00:00.000Z',
  })
}

function writeFormulaCell(
  workbook: Workbook,
  address: { row: number; column: number },
  formula: string,
  computedValue: number,
): void {
  const sheet = workbook.sheets[0]
  setCell(sheet, address, {
    rawValue: formula,
    formula,
    computedValue: { kind: 'number', value: computedValue },
    displayValue: String(computedValue),
    valueType: 'number',
    styleId: null,
    style: null,
    numberFormat: null,
    error: null,
    updatedAt: '2026-06-07T00:00:00.000Z',
  })
}

let opSeq = 1
function nextOpId(): string {
  return `op-${opSeq++}`
}

function setCellOp(
  workbook: Workbook,
  sheetId: string,
  row: number,
  column: number,
  rawValue: string,
  formula: string | null,
  computedValue: { kind: 'number'; value: number } | { kind: 'blank' },
): Operation {
  return {
    operationId: nextOpId(),
    workbookId: workbook.id,
    sequence: workbook.currentSequence + 1,
    baseSequence: workbook.currentSequence,
    actorId: 'actor-1',
    clientOperationId: nextOpId(),
    operationType: 'SET_CELL_VALUE',
    operationVersion: 1,
    payload: {
      sheetId,
      address: { row, column },
      rawValue,
      formula,
      computedValue,
      oldRawValue: null,
      oldFormula: null,
      oldComputedValue: { kind: 'blank' },
    },
    createdAt: '2026-06-07T00:00:00.000Z',
  }
}

describe('extractReferences', () => {
  it('returns [] for a literal-only formula', () => {
    const ast = parse('=1 + 2')
    expect(extractReferences(ast, 'sheet-1', () => null)).toEqual([])
  })

  it('returns a single ref for =A1', () => {
    const ast = parse('=A1')
    expect(extractReferences(ast, 'sheet-1', () => null)).toEqual([{ sheetId: 'sheet-1', row: 0, column: 0 }])
  })

  it('expands a range into per-cell refs', () => {
    const ast = parse('=SUM(A1:B2)')
    const refs = extractReferences(ast, 'sheet-1', () => null)
    expect(refs).toEqual([
      { sheetId: 'sheet-1', row: 0, column: 0 },
      { sheetId: 'sheet-1', row: 0, column: 1 },
      { sheetId: 'sheet-1', row: 1, column: 0 },
      { sheetId: 'sheet-1', row: 1, column: 1 },
    ])
  })

  it('walks binary, unary, and call branches', () => {
    const ast = parse('=-A1 + IF(B1, C1, D1)')
    const refs = extractReferences(ast, 'sheet-1', () => null)
    expect(refs.map((r) => `${r.row}:${r.column}`).sort()).toEqual(['0:0', '0:1', '0:2', '0:3'])
  })

  it('resolves cross-sheet refs via resolveSheetName', () => {
    const ast = parse("='Other'!A1")
    const refs = extractReferences(ast, 'sheet-1', (name) => (name === 'Other' ? 'sheet-2' : null))
    expect(refs).toEqual([{ sheetId: 'sheet-2', row: 0, column: 0 }])
  })

  it('drops cross-sheet refs whose name does not resolve', () => {
    const ast = parse("='Missing'!A1 + B1")
    const refs = extractReferences(ast, 'sheet-1', () => null)
    expect(refs).toEqual([{ sheetId: 'sheet-1', row: 0, column: 1 }])
  })
})

describe('DependencyGraph', () => {
  it('records precedent and dependent edges symmetrically', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)])
    expect(graph.getDirectDependents(ref('s', 0, 1))).toEqual([ref('s', 0, 0)])
    expect(graph.getFormula(ref('s', 0, 0))?.precedents).toEqual([ref('s', 0, 1)])
    expect(graph.hasFormula(ref('s', 0, 0))).toBe(true)
  })

  it('clearFormula removes both directions', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)])
    graph.clearFormula(ref('s', 0, 0))
    expect(graph.getDirectDependents(ref('s', 0, 1))).toEqual([])
    expect(graph.hasFormula(ref('s', 0, 0))).toBe(false)
    expect(graph.size()).toBe(0)
  })

  it('overwriting a formula replaces its edges', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)])
    graph.setFormula(ref('s', 0, 0), '=C1', [ref('s', 0, 2)])
    expect(graph.getDirectDependents(ref('s', 0, 1))).toEqual([])
    expect(graph.getDirectDependents(ref('s', 0, 2))).toEqual([ref('s', 0, 0)])
  })

  it('removeSheet drops formulas on the deleted sheet and returns orphaned dependents on other sheets', () => {
    const graph = new DependencyGraph()
    // sheet-1 A1 references sheet-2 B1
    graph.setFormula(ref('sheet-1', 0, 0), "='S2'!B1", [ref('sheet-2', 0, 1)])
    // sheet-2 C1 references sheet-2 D1 (intra-sheet, will be dropped wholesale)
    graph.setFormula(ref('sheet-2', 0, 2), '=D1', [ref('sheet-2', 0, 3)])
    const orphaned = graph.removeSheet('sheet-2')
    expect(orphaned).toEqual([ref('sheet-1', 0, 0)])
    expect(graph.hasFormula(ref('sheet-2', 0, 2))).toBe(false)
    expect(graph.hasFormula(ref('sheet-1', 0, 0))).toBe(true)
  })
})

describe('collectRecalcOrder', () => {
  it('returns empty when the root has no dependents', () => {
    const graph = new DependencyGraph()
    const { order, cycles } = collectRecalcOrder(graph, [ref('s', 0, 0)])
    expect(order).toEqual([])
    expect(cycles.size).toBe(0)
  })

  it('orders a single-step chain (precedent → dependent)', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)])
    const { order, cycles } = collectRecalcOrder(graph, [ref('s', 0, 1)])
    expect(order).toEqual([ref('s', 0, 0)])
    expect(cycles.size).toBe(0)
  })

  it('orders a multi-step cascade in topological order', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 1), '=A1', [ref('s', 0, 0)]) // B1 = A1
    graph.setFormula(ref('s', 0, 2), '=B1', [ref('s', 0, 1)]) // C1 = B1
    graph.setFormula(ref('s', 0, 3), '=C1', [ref('s', 0, 2)]) // D1 = C1
    const { order } = collectRecalcOrder(graph, [ref('s', 0, 0)])
    expect(order).toEqual([ref('s', 0, 1), ref('s', 0, 2), ref('s', 0, 3)])
  })

  it('detects a direct self-cycle', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=A1+1', [ref('s', 0, 0)])
    const { order, cycles } = collectRecalcOrder(graph, [ref('s', 0, 0)])
    expect(order).toEqual([ref('s', 0, 0)])
    expect(cycles.has(cellRefKey(ref('s', 0, 0)))).toBe(true)
  })

  it('detects an indirect cycle and marks both members', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)])
    graph.setFormula(ref('s', 0, 1), '=A1', [ref('s', 0, 0)])
    const { cycles } = collectRecalcOrder(graph, [ref('s', 0, 0)])
    expect(cycles.has(cellRefKey(ref('s', 0, 0)))).toBe(true)
    expect(cycles.has(cellRefKey(ref('s', 0, 1)))).toBe(true)
  })

  it('detects a 3-cycle (A→B→C→A) and marks all three members', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)]) // A1 = B1
    graph.setFormula(ref('s', 0, 1), '=C1', [ref('s', 0, 2)]) // B1 = C1
    graph.setFormula(ref('s', 0, 2), '=A1', [ref('s', 0, 0)]) // C1 = A1
    const { cycles } = collectRecalcOrder(graph, [ref('s', 0, 0)])
    expect(cycles.has(cellRefKey(ref('s', 0, 0)))).toBe(true)
    expect(cycles.has(cellRefKey(ref('s', 0, 1)))).toBe(true)
    expect(cycles.has(cellRefKey(ref('s', 0, 2)))).toBe(true)
  })

  it('detects a 4-cycle and marks all four members', () => {
    const graph = new DependencyGraph()
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)])
    graph.setFormula(ref('s', 0, 1), '=C1', [ref('s', 0, 2)])
    graph.setFormula(ref('s', 0, 2), '=D1', [ref('s', 0, 3)])
    graph.setFormula(ref('s', 0, 3), '=A1', [ref('s', 0, 0)])
    const { cycles } = collectRecalcOrder(graph, [ref('s', 0, 0)])
    for (const col of [0, 1, 2, 3]) {
      expect(cycles.has(cellRefKey(ref('s', 0, col)))).toBe(true)
    }
    expect(cycles.size).toBe(4)
  })

  it('detects a cross-sheet cycle', () => {
    const graph = new DependencyGraph()
    // sheet-1 A1 = sheet-2 A1
    graph.setFormula(ref('sheet-1', 0, 0), "='Sheet2'!A1", [ref('sheet-2', 0, 0)])
    // sheet-2 A1 = sheet-1 A1
    graph.setFormula(ref('sheet-2', 0, 0), "='Sheet1'!A1", [ref('sheet-1', 0, 0)])
    const { cycles } = collectRecalcOrder(graph, [ref('sheet-1', 0, 0)])
    expect(cycles.has(cellRefKey(ref('sheet-1', 0, 0)))).toBe(true)
    expect(cycles.has(cellRefKey(ref('sheet-2', 0, 0)))).toBe(true)
  })

  it('non-cycle dependent downstream of a cycle is still in the recalc order', () => {
    const graph = new DependencyGraph()
    // A1 ↔ B1 (cycle); C1 = B1 (depends on cycle but is not itself in the cycle)
    graph.setFormula(ref('s', 0, 0), '=B1', [ref('s', 0, 1)])
    graph.setFormula(ref('s', 0, 1), '=A1', [ref('s', 0, 0)])
    graph.setFormula(ref('s', 0, 2), '=B1', [ref('s', 0, 1)])
    const { order, cycles } = collectRecalcOrder(graph, [ref('s', 0, 0)])
    expect(cycles.has(cellRefKey(ref('s', 0, 0)))).toBe(true)
    expect(cycles.has(cellRefKey(ref('s', 0, 1)))).toBe(true)
    expect(cycles.has(cellRefKey(ref('s', 0, 2)))).toBe(false)
    // C1 must be in order so the evaluator gets a chance to read B1 (cycle) and propagate #CYCLE!
    expect(order.some((r) => r.row === 0 && r.column === 2)).toBe(true)
  })
})

describe('recomputeAffectedCells', () => {
  it('re-evaluates a formula when its precedent changes', () => {
    const workbook = makeWorkbook()
    writeRawCell(workbook, { row: 0, column: 0 }, 5)
    writeFormulaCell(workbook, { row: 0, column: 1 }, '=A1*2', 10)
    const graph = buildDependencyGraph(workbook, parse)
    // simulate A1 going from 5 to 7
    writeRawCell(workbook, { row: 0, column: 0 }, 7)
    const updates = recomputeAffectedCells(workbook, graph, [ref('sheet-1', 0, 0)], parse)
    expect(updates).toHaveLength(1)
    expect(updates[0].after).toEqual({ kind: 'number', value: 14 })
    expect(getCell(workbook.sheets[0], { row: 0, column: 1 })?.computedValue).toEqual({ kind: 'number', value: 14 })
  })

  it('propagates through a cascade in topo order', () => {
    const workbook = makeWorkbook()
    writeRawCell(workbook, { row: 0, column: 0 }, 1) // A1
    writeFormulaCell(workbook, { row: 0, column: 1 }, '=A1+1', 2) // B1 = A1+1
    writeFormulaCell(workbook, { row: 0, column: 2 }, '=B1*10', 20) // C1 = B1*10
    const graph = buildDependencyGraph(workbook, parse)
    // change A1 to 4
    writeRawCell(workbook, { row: 0, column: 0 }, 4)
    const updates = recomputeAffectedCells(workbook, graph, [ref('sheet-1', 0, 0)], parse)
    expect(updates.map((u) => `${u.ref.column}:${(u.after as { value: number }).value}`)).toEqual(['1:5', '2:50'])
  })

  it('writes #CYCLE! into every cell on a circular path', () => {
    const workbook = makeWorkbook()
    writeFormulaCell(workbook, { row: 0, column: 0 }, '=B1', 0)
    writeFormulaCell(workbook, { row: 0, column: 1 }, '=A1', 0)
    const graph = buildDependencyGraph(workbook, parse)
    const updates = recomputeAffectedCells(workbook, graph, [ref('sheet-1', 0, 0)], parse)
    const a1 = getCell(workbook.sheets[0], { row: 0, column: 0 })
    const b1 = getCell(workbook.sheets[0], { row: 0, column: 1 })
    expect(a1?.computedValue).toEqual({ kind: 'error', code: '#CYCLE!' })
    expect(b1?.computedValue).toEqual({ kind: 'error', code: '#CYCLE!' })
    expect(updates.every((u) => u.isCycle)).toBe(true)
  })

  it('recovers from a cycle once the offending edge is removed', () => {
    const workbook = makeWorkbook()
    writeFormulaCell(workbook, { row: 0, column: 0 }, '=B1', 0)
    writeFormulaCell(workbook, { row: 0, column: 1 }, '=A1', 0)
    const graph = buildDependencyGraph(workbook, parse)
    // break the cycle by overwriting B1 with literal 5
    writeRawCell(workbook, { row: 0, column: 1 }, 5)
    graph.clearFormula(ref('sheet-1', 0, 1))
    const updates = recomputeAffectedCells(workbook, graph, [ref('sheet-1', 0, 1)], parse)
    expect(updates).toHaveLength(1)
    expect(updates[0].after).toEqual({ kind: 'number', value: 5 })
    expect(getCell(workbook.sheets[0], { row: 0, column: 0 })?.computedValue).toEqual({ kind: 'number', value: 5 })
  })
})

describe('applyOperationWithRecalc end-to-end', () => {
  it('SET_CELL_VALUE on a precedent fans out to dependents', () => {
    opSeq = 1
    const workbook = makeWorkbook()
    writeRawCell(workbook, { row: 0, column: 0 }, 10) // A1 = 10
    writeFormulaCell(workbook, { row: 0, column: 1 }, '=A1*3', 30) // B1 = A1*3
    const graph = buildDependencyGraph(workbook, parse)

    const op = setCellOp(workbook, 'sheet-1', 0, 0, '7', null, { kind: 'number', value: 7 })
    const result = applyOperationWithRecalc(workbook, op, { graph, parseFormula: parse })

    expect(result.applied.appliedSequence).toBe(1)
    expect(result.recalculated).toHaveLength(1)
    expect(result.recalculated[0].after).toEqual({ kind: 'number', value: 21 })
    expect(getCell(workbook.sheets[0], { row: 0, column: 1 })?.computedValue).toEqual({ kind: 'number', value: 21 })
  })

  it('setting a new formula in a cell registers it in the graph', () => {
    opSeq = 1
    const workbook = makeWorkbook()
    writeRawCell(workbook, { row: 0, column: 0 }, 4)
    const graph = buildDependencyGraph(workbook, parse)
    expect(graph.size()).toBe(0)

    const op: Operation = {
      operationId: nextOpId(),
      workbookId: workbook.id,
      sequence: workbook.currentSequence + 1,
      baseSequence: workbook.currentSequence,
      actorId: 'actor-1',
      clientOperationId: nextOpId(),
      operationType: 'SET_CELL_VALUE',
      operationVersion: 1,
      payload: {
        sheetId: 'sheet-1',
        address: { row: 0, column: 1 },
        rawValue: '=A1+1',
        formula: '=A1+1',
        computedValue: { kind: 'number', value: 5 },
        oldRawValue: null,
        oldFormula: null,
        oldComputedValue: { kind: 'blank' },
      },
      createdAt: '2026-06-07T00:00:00.000Z',
    }
    applyOperationWithRecalc(workbook, op, { graph, parseFormula: parse })
    expect(graph.size()).toBe(1)
    expect(graph.hasFormula(ref('sheet-1', 0, 1))).toBe(true)
    expect(graph.getDirectDependents(ref('sheet-1', 0, 0))).toEqual([ref('sheet-1', 0, 1)])
  })

  it('DELETE_SHEET turns cross-sheet dependent formulas into #REF!', () => {
    opSeq = 1
    const workbook = makeWorkbook()
    // Add a second sheet via op so we exercise the normal path
    const createSheetOp: Operation = {
      operationId: nextOpId(),
      workbookId: workbook.id,
      sequence: workbook.currentSequence + 1,
      baseSequence: workbook.currentSequence,
      actorId: 'actor-1',
      clientOperationId: nextOpId(),
      operationType: 'CREATE_SHEET',
      operationVersion: 1,
      payload: { sheetId: 'sheet-2', name: 'Sheet2' },
      createdAt: '2026-06-07T00:00:00.000Z',
    }
    applyOperation(workbook, createSheetOp)

    // Put A1 on sheet-2 = 9
    setCell(
      workbook.sheets.find((s) => s.id === 'sheet-2')!,
      { row: 0, column: 0 },
      {
        rawValue: '9',
        formula: null,
        computedValue: { kind: 'number', value: 9 },
        displayValue: '9',
        valueType: 'number',
        styleId: null,
        style: null,
        numberFormat: null,
        error: null,
        updatedAt: '2026-06-07T00:00:00.000Z',
      },
    )

    // Sheet1 A1 = ='Sheet2'!A1
    writeFormulaCell(workbook, { row: 0, column: 0 }, "='Sheet2'!A1", 9)
    const graph = buildDependencyGraph(workbook, parse)
    expect(graph.getDirectDependents(ref('sheet-2', 0, 0))).toEqual([ref('sheet-1', 0, 0)])

    const deleteSheetOp: Operation = {
      operationId: nextOpId(),
      workbookId: workbook.id,
      sequence: workbook.currentSequence + 1,
      baseSequence: workbook.currentSequence,
      actorId: 'actor-1',
      clientOperationId: nextOpId(),
      operationType: 'DELETE_SHEET',
      operationVersion: 1,
      payload: { sheetId: 'sheet-2' },
      createdAt: '2026-06-07T00:00:00.000Z',
    }
    const result = applyOperationWithRecalc(workbook, deleteSheetOp, { graph, parseFormula: parse })

    expect(result.recalculated).toHaveLength(1)
    expect(result.recalculated[0].after).toMatchObject({ kind: 'error', code: '#REF!' })
    const a1 = getCell(workbook.sheets[0], { row: 0, column: 0 })
    expect(a1?.computedValue).toMatchObject({ kind: 'error', code: '#REF!' })
  })

  it('buildDependencyGraph reconstructs precedents for every formula cell', () => {
    const workbook = makeWorkbook()
    writeRawCell(workbook, { row: 0, column: 0 }, 1)
    writeFormulaCell(workbook, { row: 0, column: 1 }, '=A1+10', 11)
    writeFormulaCell(workbook, { row: 0, column: 2 }, '=SUM(A1:B1)', 12)
    const graph = buildDependencyGraph(workbook, parse)
    expect(graph.size()).toBe(2)
    // B1 depends on A1; C1 depends on A1 and B1
    const directOnA1 = graph
      .getDirectDependents(ref('sheet-1', 0, 0))
      .map(cellRefKey)
      .sort()
    expect(directOnA1).toEqual([cellRefKey(ref('sheet-1', 0, 1)), cellRefKey(ref('sheet-1', 0, 2))])
    expect(graph.getDirectDependents(ref('sheet-1', 0, 1))).toEqual([ref('sheet-1', 0, 2)])
  })
})
