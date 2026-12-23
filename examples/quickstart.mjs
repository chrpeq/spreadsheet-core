// End-to-end tour of the public API, run against the built package:
//   pnpm run example
// Every edit is an operation appended to a log; the log alone rebuilds the
// workbook, and each op can be inverted for undo.
import assert from 'node:assert/strict'
import {
  applyOperation,
  createWorkbook,
  getCell,
  invertOperation,
  replayOperations,
  serializeWorkbook,
} from 'spreadsheet-core'
import { csvToWorkbook, workbookToCsv } from 'spreadsheet-core/csv'
import { exportWorkbookToXwbk, importWorkbookFromXwbk } from 'spreadsheet-core/xwbk'

const createdAt = '2026-01-01T00:00:00.000Z'
const fresh = () =>
  createWorkbook({ id: 'demo', name: 'Demo', createdAt, initialSheetId: 'sheet-1', initialSheetName: 'Costs' })

const log = []
function append(workbook, operationType, payload) {
  const sequence = workbook.currentSequence + 1
  const op = {
    operationId: `op-${sequence}`,
    workbookId: workbook.id,
    sequence,
    baseSequence: sequence - 1,
    actorId: 'operator',
    clientOperationId: `client-${sequence}`,
    operationType,
    operationVersion: 1,
    payload,
    createdAt,
  }
  applyOperation(workbook, op)
  log.push(op)
  return op
}

function setCell(workbook, row, column, raw) {
  const sheet = workbook.sheets[0]
  const before = getCell(sheet, { row, column })
  const formula = raw.startsWith('=') ? raw : null
  return append(workbook, 'SET_CELL_VALUE', {
    sheetId: sheet.id,
    address: { row, column },
    rawValue: raw,
    formula,
    // Advisory only for formula cells: apply re-evaluates them.
    computedValue: formula
      ? { kind: 'blank' }
      : Number.isFinite(Number(raw))
        ? { kind: 'number', value: Number(raw) }
        : { kind: 'string', value: raw },
    oldRawValue: before?.rawValue ?? null,
    oldFormula: before?.formula ?? null,
    oldComputedValue: before?.computedValue ?? { kind: 'blank' },
  })
}

const value = (workbook, row, column) => getCell(workbook.sheets[0], { row, column })?.computedValue

// 1. Values and a formula; dependents recalculate inside apply.
const wb = fresh()
setCell(wb, 0, 0, 'Labour')
setCell(wb, 0, 1, '1200')
setCell(wb, 1, 0, 'Plant')
setCell(wb, 1, 1, '800')
setCell(wb, 2, 0, 'Total')
setCell(wb, 2, 1, '=ROUND(SUM(B1:B2)*1.1, 2)')
console.log('total            ', value(wb, 2, 1))
assert.equal(value(wb, 2, 1).value, 2200)

// 2. Undo: invert the last edit to B2 and append the inverse as a new op.
const edit = setCell(wb, 1, 1, '1800')
console.log('after edit       ', value(wb, 2, 1))
assert.equal(value(wb, 2, 1).value, 3300)
const inverse = invertOperation(edit)
append(wb, inverse.operationType, inverse.payload)
console.log('after undo       ', value(wb, 2, 1))
assert.equal(value(wb, 1, 1).value, 800)

// 3. Replay: the log alone rebuilds identical state.
const replayed = replayOperations(fresh(), log)
assert.deepEqual(serializeWorkbook(replayed), serializeWorkbook(wb))
console.log('replay identical  true')

// 4. A circular reference is an error value, not a hang.
setCell(wb, 3, 0, '=A5')
setCell(wb, 4, 0, '=A4+1')
console.log('cycle            ', value(wb, 3, 0))
assert.equal(value(wb, 3, 0).code, '#CYCLE!')

// 5. Formats: CSV out and in, .xwbk round trip with checksum verification.
const csv = workbookToCsv(wb)
console.log('csv              ', JSON.stringify(csv.split('\r\n').slice(0, 3)))
const { workbook: fromCsv } = csvToWorkbook(csv, { workbookId: 'csv', sheetId: 's', createdAt })
assert.equal(getCell(fromCsv.sheets[0], { row: 1, column: 1 })?.computedValue.value, 800)
const packaged = await exportWorkbookToXwbk(wb, { exportedAt: createdAt })
const reopened = await importWorkbookFromXwbk(packaged)
assert.deepEqual(serializeWorkbook(reopened), serializeWorkbook(wb))
console.log('xwbk bytes       ', packaged.byteLength)
console.log('ok')
