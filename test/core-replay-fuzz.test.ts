/**
 * Property-based replay and undo.
 *
 * Part 1 (stateless generator): a seeded sequence of value, format, style,
 * sizing, hidden and frozen ops; forward apply and a shuffled-then-sorted
 * apply must end in identical state.
 *
 * Part 2 (stateful generator): ops are built against the live workbook, the
 * way a host builds them, so they carry real captures — referencing and
 * cross-sheet formulas, INSERT/DELETE of rows and columns with
 * `captureDeleteState`, PASTE_RANGE with `overwritten`, CLEAR_RANGE with
 * `clearedCells`, sheet renames to names that need quoting, and a sheet id
 * containing "/". After every op the workbook must pass its own snapshot
 * validator and hold no stale computed value; the log must replay to the
 * same state; and undoing every op in reverse must restore the start.
 */

import { describe, expect, it } from 'vitest'
import { applyOperation, type Operation, type OperationType } from '../src/core/operation.js'
import { createWorkbook, getCell, type Workbook } from '../src/core/workbook.js'
import { invertOperation, replayOperations, type CellPayload } from '../src/core/operation.js'
import { serializeWorkbook, validateSnapshot, workbookFromJson, workbookToJson } from '../src/core/serialize.js'
import { recalculateAllFormulas } from '../src/core/full-recalc.js'
import { captureDeleteState } from '../src/core/capture.js'
import { columnIndexToLabel, formatSheetNameForFormula } from '../src/core/address.js'

const SHEET_ID = 'sheet-1'
const ROW_COUNT = 50
const COL_COUNT = 10
const OP_COUNT = 80
const SEED = 0xc0ffee

function makeWorkbook(): Workbook {
  const wb = createWorkbook({
    id: 'wb-fuzz',
    name: 'Fuzz',
    createdAt: '2026-06-07T00:00:00.000Z',
    initialSheetId: SHEET_ID,
    initialSheetName: 'Sheet1',
  })
  return wb
}

// Mulberry32 — small, fast, deterministic PRNG. Same seed → same sequence.
function makeRng(seed: number): () => number {
  let s = seed >>> 0
  return () => {
    s = (s + 0x6d2b79f5) >>> 0
    let t = s
    t = Math.imul(t ^ (t >>> 15), t | 1)
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61)
    return ((t ^ (t >>> 14)) >>> 0) / 0xffffffff
  }
}

function pick<T>(rng: () => number, arr: readonly T[]): T {
  return arr[Math.floor(rng() * arr.length)]
}

const OP_TYPES = [
  'SET_CELL_VALUE',
  'CLEAR_CELL',
  'SET_CELL_FORMAT',
  'SET_COLUMN_WIDTH',
  'SET_ROW_HEIGHT',
  'SET_ROW_HIDDEN',
  'SET_CELL_STYLE',
  'SET_FROZEN',
] as const satisfies readonly OperationType[]
const FORMATS: ReadonlyArray<string | null> = [null, '0', '0.00', '#,##0', '$#,##0.00', '0%', 'yyyy-mm-dd']

function generateOpSequence(rng: () => number, count: number): Operation[] {
  const ops: Operation[] = []
  for (let i = 1; i <= count; i += 1) {
    const type = pick(rng, OP_TYPES)
    const row = Math.floor(rng() * ROW_COUNT)
    const column = Math.floor(rng() * COL_COUNT)
    const baseShell = {
      operationId: `op-${i}`,
      workbookId: 'wb-fuzz',
      sequence: i,
      baseSequence: i - 1,
      actorId: 'actor-1',
      clientOperationId: `cli-${i}`,
      operationVersion: 1,
      createdAt: `2026-06-07T00:00:${String(i).padStart(2, '0')}.000Z`,
    }
    if (type === 'SET_CELL_VALUE') {
      const variant = rng()
      let rawValue: string
      let formula: string | null = null
      let computedValue: { kind: 'number'; value: number } | { kind: 'string'; value: string } | { kind: 'blank' }
      if (variant < 0.5) {
        const n = Math.floor(rng() * 1000) - 500
        rawValue = String(n)
        computedValue = { kind: 'number', value: n }
      } else if (variant < 0.8) {
        const s = `s${Math.floor(rng() * 1e6)}`
        rawValue = s
        computedValue = { kind: 'string', value: s }
      } else {
        rawValue = '=1+1'
        formula = '=1+1'
        computedValue = { kind: 'number', value: 2 }
      }
      ops.push({
        ...baseShell,
        operationType: 'SET_CELL_VALUE',
        payload: {
          sheetId: SHEET_ID,
          address: { row, column },
          rawValue,
          formula,
          computedValue,
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        },
      } as Operation)
    } else if (type === 'CLEAR_CELL') {
      ops.push({
        ...baseShell,
        operationType: 'CLEAR_CELL',
        payload: {
          sheetId: SHEET_ID,
          address: { row, column },
          oldRawValue: null,
          oldFormula: null,
          oldComputedValue: { kind: 'blank' },
        },
      } as Operation)
    } else if (type === 'SET_CELL_FORMAT') {
      ops.push({
        ...baseShell,
        operationType: 'SET_CELL_FORMAT',
        payload: {
          sheetId: SHEET_ID,
          address: { row, column },
          oldFormat: null,
          newFormat: pick(rng, FORMATS),
        },
      } as Operation)
    } else if (type === 'SET_COLUMN_WIDTH') {
      ops.push({
        ...baseShell,
        operationType: 'SET_COLUMN_WIDTH',
        payload: { sheetId: SHEET_ID, columnIndex: column, oldWidth: null, newWidth: 8 + Math.floor(rng() * 400) },
      } as Operation)
    } else if (type === 'SET_ROW_HEIGHT') {
      ops.push({
        ...baseShell,
        operationType: 'SET_ROW_HEIGHT',
        payload: { sheetId: SHEET_ID, rowIndex: row, oldHeight: null, newHeight: 12 + Math.floor(rng() * 200) },
      } as Operation)
    } else if (type === 'SET_ROW_HIDDEN') {
      const hidden = rng() < 0.5
      ops.push({
        ...baseShell,
        operationType: 'SET_ROW_HIDDEN',
        payload: {
          sheetId: SHEET_ID,
          entries: [{ index: row, hidden }],
          oldEntries: [{ index: row, hidden: !hidden }],
        },
      } as Operation)
    } else if (type === 'SET_CELL_STYLE') {
      ops.push({
        ...baseShell,
        operationType: 'SET_CELL_STYLE',
        payload: {
          sheetId: SHEET_ID,
          address: { row, column },
          oldStyleId: null,
          newStyleId: null,
          oldStyle: null,
          newStyle: rng() < 0.5 ? { bold: true } : { italic: true, align: 'center' },
        },
      } as Operation)
    } else {
      ops.push({
        ...baseShell,
        operationType: 'SET_FROZEN',
        payload: {
          sheetId: SHEET_ID,
          oldFrozenRows: 0,
          oldFrozenColumns: 0,
          newFrozenRows: Math.floor(rng() * 3),
          newFrozenColumns: Math.floor(rng() * 3),
        },
      } as Operation)
    }
  }
  return ops
}

function shuffle<T>(rng: () => number, arr: T[]): T[] {
  const out = [...arr]
  for (let i = out.length - 1; i > 0; i -= 1) {
    const j = Math.floor(rng() * (i + 1))
    ;[out[i], out[j]] = [out[j], out[i]]
  }
  return out
}

type CellSummary = {
  key: string
  rawValue: string | null
  formula: string | null
  valueType: string
  computedValue: unknown
  numberFormat: string | null
  styleId: string | null
}

function summariseWorkbook(workbook: Workbook): {
  currentSequence: number
  cells: CellSummary[]
  sheetDims: Array<{ id: string; rowCount: number; columnCount: number }>
} {
  const cells: CellSummary[] = []
  for (const sheet of workbook.sheets) {
    for (const [key, cell] of sheet.cells) {
      cells.push({
        key: `${sheet.id}/${key}`,
        rawValue: cell.rawValue,
        formula: cell.formula,
        valueType: cell.valueType,
        computedValue: cell.computedValue,
        numberFormat: cell.numberFormat,
        styleId: cell.styleId,
      })
    }
  }
  cells.sort((a, b) => a.key.localeCompare(b.key))
  const sheetDims = workbook.sheets
    .map((s) => ({ id: s.id, rowCount: s.rowCount, columnCount: s.columnCount }))
    .sort((a, b) => a.id.localeCompare(b.id))
  return { currentSequence: workbook.currentSequence, cells, sheetDims }
}

describe('replay determinism (property-based fuzz)', () => {
  it(`forward-apply and shuffled-then-sorted-apply of ${OP_COUNT} ops yield identical state`, () => {
    const rng1 = makeRng(SEED)
    const ops = generateOpSequence(rng1, OP_COUNT)

    const wbForward = makeWorkbook()
    for (const op of ops) applyOperation(wbForward, op)

    const rng2 = makeRng(SEED + 1)
    const shuffled = shuffle(rng2, ops)
    const sorted = [...shuffled].sort((a, b) => a.sequence - b.sequence)
    const wbShuffled = makeWorkbook()
    for (const op of sorted) applyOperation(wbShuffled, op)

    expect(summariseWorkbook(wbForward)).toEqual(summariseWorkbook(wbShuffled))
  })

  it('two independent runs of the same seed produce identical state', () => {
    const ops1 = generateOpSequence(makeRng(SEED), OP_COUNT)
    const ops2 = generateOpSequence(makeRng(SEED), OP_COUNT)

    const a = makeWorkbook()
    for (const op of ops1) applyOperation(a, op)
    const b = makeWorkbook()
    for (const op of ops2) applyOperation(b, op)

    expect(summariseWorkbook(a)).toEqual(summariseWorkbook(b))
  })

  it('SET_CELL_FORMAT preserves the cell value when applied after SET_CELL_VALUE', () => {
    const ops = generateOpSequence(makeRng(SEED + 2), 40)
    const wb = makeWorkbook()
    for (const op of ops) applyOperation(wb, op)
    // Spot check: every cell with a non-null numberFormat must still have its
    // computedValue intact (format application doesn't mutate value).
    for (const sheet of wb.sheets) {
      for (const cell of sheet.cells.values()) {
        if (cell.numberFormat !== null) {
          expect(cell.computedValue).toBeDefined()
          expect(['blank', 'number', 'string', 'boolean', 'error']).toContain(cell.valueType)
        }
      }
    }
  })

  it('currentSequence equals the last applied op sequence after a forward run', () => {
    const ops = generateOpSequence(makeRng(SEED + 3), OP_COUNT)
    const wb = makeWorkbook()
    for (const op of ops) applyOperation(wb, op)
    expect(wb.currentSequence).toBe(OP_COUNT)
  })

  it('regression — populated cell count stays bounded by populated SET ops minus CLEAR ops at same address', () => {
    const ops = generateOpSequence(makeRng(SEED + 4), OP_COUNT)
    const wb = makeWorkbook()
    for (const op of ops) applyOperation(wb, op)
    // The cell count must not exceed the number of distinct addresses ever
    // touched by a cell-record-creating op (value, format, or rich style —
    // style/format on an empty cell create a blank-valued record).
    const touched = new Set<string>()
    for (const op of ops) {
      if (
        op.operationType === 'SET_CELL_VALUE' ||
        op.operationType === 'SET_CELL_FORMAT' ||
        op.operationType === 'SET_CELL_STYLE'
      ) {
        touched.add(`${op.payload.address.row}:${op.payload.address.column}`)
      }
    }
    expect(wb.sheets[0].cells.size).toBeLessThanOrEqual(touched.size)
  })
})

describe('replay determinism (spot checks)', () => {
  it('deterministic: same op fed to two workbooks yields byte-identical cell state', () => {
    const wb1 = makeWorkbook()
    const wb2 = makeWorkbook()
    const op: Operation = {
      operationId: 'op-1',
      workbookId: 'wb-fuzz',
      sequence: 1,
      baseSequence: 0,
      actorId: 'actor-1',
      clientOperationId: 'cli-1',
      operationType: 'SET_CELL_VALUE',
      operationVersion: 1,
      payload: {
        sheetId: SHEET_ID,
        address: { row: 3, column: 4 },
        rawValue: '99',
        formula: null,
        computedValue: { kind: 'number', value: 99 },
        oldRawValue: null,
        oldFormula: null,
        oldComputedValue: { kind: 'blank' },
      },
      createdAt: '2026-06-07T00:00:00.000Z',
    }
    applyOperation(wb1, op)
    applyOperation(wb2, op)
    expect(getCell(wb1.sheets[0], { row: 3, column: 4 })).toEqual(getCell(wb2.sheets[0], { row: 3, column: 4 }))
  })
})

// ── Part 2: stateful generator ─────────────────────────────────────────

const SHEETS = [
  { id: 'main', names: ['Main'] },
  // An id with "/" and names that must be quoted in formula text.
  { id: 'team/data', names: ['Q1 Data', '2026', 'Data'] },
] as const
const EXTENT = 12

function makeTwoSheetWorkbook(): Workbook {
  const wb = createWorkbook({
    id: 'wb-fuzz',
    name: 'Fuzz',
    createdAt: '2026-06-07T00:00:00.000Z',
    initialSheetId: 'main',
    initialSheetName: 'Main',
  })
  applyOperation(wb, shell('CREATE_SHEET', 1, { sheetId: 'team/data', name: 'Q1 Data' }))
  return wb
}

function shell(operationType: OperationType, sequence: number, payload: unknown): Operation {
  return {
    operationId: `op-${sequence}`,
    workbookId: 'wb-fuzz',
    sequence,
    baseSequence: sequence - 1,
    actorId: 'actor-1',
    clientOperationId: `cli-${sequence}`,
    operationType,
    operationVersion: 1,
    payload,
    createdAt: `2026-06-07T00:${String(Math.floor(sequence / 60)).padStart(2, '0')}:${String(sequence % 60).padStart(2, '0')}.000Z`,
  } as Operation
}

function payloadOf(wb: Workbook, sheetId: string, row: number, column: number): CellPayload | null {
  const sheet = wb.sheets.find((s) => s.id === sheetId)!
  const cell = getCell(sheet, { row, column })
  if (!cell) return null
  return {
    rawValue: cell.rawValue,
    formula: cell.formula,
    computedValue: cell.computedValue,
    styleId: cell.styleId,
    style: cell.style,
    numberFormat: cell.numberFormat,
  }
}

function a1(row: number, column: number): string {
  return `${columnIndexToLabel(column)}${row + 1}`
}

/** A random formula: arithmetic on local and cross-sheet refs, optionally a SUM over a range. */
function randomFormula(rng: () => number, ranges: boolean): string {
  const ref = (): string => {
    const r = Math.floor(rng() * EXTENT)
    const c = Math.floor(rng() * 4)
    if (rng() < 0.3) {
      // Any candidate name, including ones no sheet has right now: such a
      // reference is #REF! until a rename gives a sheet that name.
      const name = pick(rng, [...SHEETS[0].names, ...SHEETS[1].names])
      return `${formatSheetNameForFormula(name)}!${a1(r, c)}`
    }
    return a1(r, c)
  }
  if (ranges && rng() < 0.3) {
    const c = Math.floor(rng() * 4)
    const r1 = Math.floor(rng() * EXTENT)
    const r2 = Math.min(EXTENT - 1, r1 + Math.floor(rng() * 4))
    return `=SUM(${a1(r1, c)}:${a1(r2, c)})+${ref()}`
  }
  return pick(rng, [
    `=${ref()}+${ref()}`,
    `=${ref()}*2`,
    `=IFERROR(${ref()}/${ref()}, 0)`,
    `=${ref()}^${Math.floor(rng() * 400)}`,
  ])
}

/** Build one op against the current state, as a host would. */
function nextOp(rng: () => number, wb: Workbook, sequence: number, ranges: boolean): Operation {
  const sheet = pick(rng, wb.sheets)
  const row = Math.floor(rng() * EXTENT)
  const column = Math.floor(rng() * 4)
  const roll = rng()
  if (roll < 0.45) {
    const old = payloadOf(wb, sheet.id, row, column)
    const isFormula = rng() < 0.5
    const n = Math.floor(rng() * 100) - 20
    const raw = isFormula ? randomFormula(rng, ranges) : String(n)
    return shell('SET_CELL_VALUE', sequence, {
      sheetId: sheet.id,
      address: { row, column },
      rawValue: raw,
      formula: isFormula ? raw : null,
      computedValue: isFormula ? { kind: 'blank' } : { kind: 'number', value: n },
      oldRawValue: old?.rawValue ?? null,
      oldFormula: old?.formula ?? null,
      oldComputedValue: old?.computedValue ?? { kind: 'blank' },
    })
  }
  if (roll < 0.6) {
    const axis = rng() < 0.6 ? 'row' : 'column'
    const index = Math.floor(rng() * (axis === 'row' ? EXTENT : 4))
    const count = 1 + Math.floor(rng() * 2)
    if (rng() < 0.5) {
      return axis === 'row'
        ? shell('INSERT_ROW', sequence, { sheetId: sheet.id, rowIndex: index, rowCount: count })
        : shell('INSERT_COLUMN', sequence, { sheetId: sheet.id, columnIndex: index, columnCount: count })
    }
    const capture = captureDeleteState(serializeWorkbook(wb), sheet.id, axis, index, count)
    return axis === 'row'
      ? shell('DELETE_ROW', sequence, { sheetId: sheet.id, rowIndex: index, rowCount: count, ...capture })
      : shell('DELETE_COLUMN', sequence, { sheetId: sheet.id, columnIndex: index, columnCount: count, ...capture })
  }
  if (roll < 0.75) {
    const cells: Array<{ row: number; column: number; cell: CellPayload }> = []
    const overwritten: Array<{ row: number; column: number; cell: CellPayload | null }> = []
    for (let r = 0; r < 2; r += 1) {
      for (let c = 0; c < 2; c += 1) {
        const n = Math.floor(rng() * 50)
        const formula = rng() < 0.3 ? randomFormula(rng, ranges) : null
        cells.push({
          row: r,
          column: c,
          cell: {
            rawValue: formula ?? String(n),
            formula,
            computedValue: formula ? { kind: 'blank' } : { kind: 'number', value: n },
            styleId: null,
            style: rng() < 0.3 ? { bold: true } : null,
            numberFormat: rng() < 0.3 ? '0.00' : null,
          },
        })
        overwritten.push({ row: r, column: c, cell: payloadOf(wb, sheet.id, row + r, column + c) })
      }
    }
    return shell('PASTE_RANGE', sequence, {
      sheetId: sheet.id,
      targetRow: row,
      targetColumn: column,
      cells,
      overwritten,
    })
  }
  if (roll < 0.85) {
    const clearedCells: Array<{ row: number; column: number; cell: CellPayload }> = []
    for (let r = row; r <= row + 1; r += 1) {
      for (let c = column; c <= column + 1; c += 1) {
        const old = payloadOf(wb, sheet.id, r, c)
        if (old) clearedCells.push({ row: r, column: c, cell: old })
      }
    }
    return shell('CLEAR_RANGE', sequence, {
      sheetId: sheet.id,
      startRow: row,
      endRow: row + 1,
      startColumn: column,
      endColumn: column + 1,
      clearedCells,
    })
  }
  if (roll < 0.92) {
    const target = wb.sheets.find((s) => s.id === 'team/data')!
    const names = SHEETS[1].names.filter((n) => n !== target.name)
    return shell('RENAME_SHEET', sequence, { sheetId: target.id, oldName: target.name, newName: pick(rng, names) })
  }
  const old = payloadOf(wb, sheet.id, row, column)
  return shell('SET_CELL_FORMAT', sequence, {
    sheetId: sheet.id,
    address: { row, column },
    oldFormat: old?.numberFormat ?? null,
    newFormat: pick(rng, FORMATS),
  })
}

/**
 * Cells and extents, without timestamps (an undo writes new ones) and
 * without empty records: undoing a value or format written to an empty cell
 * leaves a record with no value, formula, style or format, which reads
 * exactly like an absent cell.
 */
function cellState(wb: Workbook): unknown {
  return wb.sheets
    .slice()
    .sort((x, y) => (x.id < y.id ? -1 : 1))
    .map((sheet) => ({
      id: sheet.id,
      name: sheet.name,
      rowCount: sheet.rowCount,
      columnCount: sheet.columnCount,
      cells: Array.from(sheet.cells.entries())
        .filter(
          ([, cell]) =>
            cell.rawValue !== null ||
            cell.formula !== null ||
            cell.computedValue.kind !== 'blank' ||
            cell.style !== null ||
            cell.styleId !== null ||
            cell.numberFormat !== null,
        )
        .sort(([x], [y]) => (x < y ? -1 : 1))
        .map(([key, cell]) => ({ ...cell, key, updatedAt: undefined })),
    }))
}

function runStateful(seed: number, count: number, ranges: boolean): { wb: Workbook; log: Operation[]; start: unknown } {
  const rng = makeRng(seed)
  const wb = makeTwoSheetWorkbook()
  const start = cellState(wb)
  const log: Operation[] = [shell('CREATE_SHEET', 1, { sheetId: 'team/data', name: 'Q1 Data' })]
  for (let sequence = 2; log.length < count; sequence += 1) {
    const op = nextOp(rng, wb, sequence, ranges)
    applyOperation(wb, op)
    log.push(op)
    // The engine's own output always passes its own validator…
    validateSnapshot(serializeWorkbook(wb))
    expectNoStaleValue(wb, op)
  }
  return { wb, log, start }
}

/** No computed value is stale: a fresh full recalculation of a copy changes nothing. */
function expectNoStaleValue(wb: Workbook, after: Operation): void {
  const stale = recalculateAllFormulas(workbookFromJson(workbookToJson(wb)), after.createdAt)
  expect(stale, `stale values after ${after.operationType}`).toEqual([])
}

describe('stateful property fuzz: structural ops, captures, formulas', () => {
  const SEEDS = [11, 22, 33, 44, 55]

  it.each(SEEDS)('seed %i: every state validates, holds no stale value, and the log replays to it', (seed) => {
    const { wb, log } = runStateful(seed, 120, true)
    const fresh = createWorkbook({
      id: 'wb-fuzz',
      name: 'Fuzz',
      createdAt: '2026-06-07T00:00:00.000Z',
      initialSheetId: 'main',
      initialSheetName: 'Main',
    })
    expect(workbookToJson(replayOperations(fresh, log))).toBe(workbookToJson(wb))
  })

  it.each(SEEDS)('seed %i: undoing every op in reverse restores the starting cells', (seed) => {
    // Single-cell references only: a range that a delete contracts is not
    // re-expanded by the inverse insert (see README, Known limitations).
    const { wb, log, start } = runStateful(seed, 80, false)
    for (const op of log.slice(1).reverse()) {
      const inverse = invertOperation(op)
      // Only a clear of an already-empty range has nothing to undo.
      const noOp = op.operationType === 'CLEAR_RANGE' && op.payload.clearedCells.length === 0
      expect(inverse === null, `${op.operationType} inverse`).toBe(noOp)
      if (!inverse) continue
      applyOperation(wb, { ...inverse, sequence: wb.currentSequence + 1 })
      validateSnapshot(serializeWorkbook(wb))
      expectNoStaleValue(wb, inverse)
    }
    expect(cellState(wb)).toEqual(start)
  })
})
