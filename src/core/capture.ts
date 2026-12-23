import type { CellStyle, CellValue, NamedRange } from './workbook.js'
import type { RefLossEntry, SheetRestorePayload } from './operation-types.js'
import type { SheetSnapshot, WorkbookSnapshot } from './serialize.js'
import { shiftReferencesWithLoss } from './formula/rewrite.js'

type CapturedCell = {
  row: number
  column: number
  cell: {
    rawValue: string | null
    formula: string | null
    computedValue: CellValue
    styleId: string | null
    style: CellStyle | null
    numberFormat?: string | null
  }
}

/**
 * Capture the state a row/column delete destroys: the band's cells
 * plus every formula workbook-wide that would gain a #REF! from the delete.
 * Both feed the op payload so `invertOperation` can fully restore.
 */
export function captureDeleteState(
  workbook: WorkbookSnapshot,
  sheetId: string,
  axis: 'row' | 'column',
  index: number,
  count: number,
): { deletedCells: CapturedCell[]; refLossFormulas: RefLossEntry[] } {
  const sheet = workbook.sheets.find((s) => s.id === sheetId)
  if (!sheet) return { deletedCells: [], refLossFormulas: [] }
  const inBand = (cell: { row: number; column: number }): boolean => {
    const coord = axis === 'row' ? cell.row : cell.column
    return coord >= index && coord < index + count
  }
  const deletedCells: CapturedCell[] = sheet.cells.filter(inBand).map((cell) => ({
    row: cell.row,
    column: cell.column,
    cell: {
      rawValue: cell.rawValue,
      formula: cell.formula,
      computedValue: cell.computedValue,
      styleId: cell.styleId,
      style: cell.style ?? null,
      numberFormat: cell.numberFormat ?? null,
    },
  }))
  const refLossFormulas: RefLossEntry[] = []
  for (const s of workbook.sheets) {
    for (const cell of s.cells) {
      if (!cell.formula) continue
      if (s.id === sheetId && inBand(cell)) continue // already in deletedCells
      const rewritten = shiftReferencesWithLoss(cell.formula, {
        targetSheetName: sheet.name,
        hostSheetName: s.name,
        axis,
        kind: 'delete',
        index,
        count,
      })
      if (rewritten?.lostReference) {
        refLossFormulas.push({
          sheetId: s.id,
          row: cell.row,
          column: cell.column,
          formula: cell.formula,
          rawValue: cell.rawValue,
        })
      }
    }
  }
  return { deletedCells, refLossFormulas }
}

/**
 * Capture a full sheet for DELETE_SHEET inversion, including its protection
 * state and the named ranges anchored on it, so undo restores them.
 */
export function captureSheetState(sheet: SheetSnapshot, workbookNamedRanges?: NamedRange[]): SheetRestorePayload {
  const anchoredNames = (workbookNamedRanges ?? []).filter((n) => n.sheetId === sheet.id)
  return {
    name: sheet.name,
    index: sheet.index,
    rowCount: sheet.rowCount,
    columnCount: sheet.columnCount,
    columnWidths: sheet.columnWidths,
    rowHeights: sheet.rowHeights,
    hiddenRows: sheet.hiddenRows,
    hiddenColumns: sheet.hiddenColumns,
    frozenRows: sheet.frozenRows,
    frozenColumns: sheet.frozenColumns,
    ...(sheet.protectedRanges && sheet.protectedRanges.length > 0 ? { protectedRanges: sheet.protectedRanges } : {}),
    ...(anchoredNames.length > 0 ? { namedRanges: anchoredNames } : {}),
    cells: sheet.cells.map((cell) => ({
      row: cell.row,
      column: cell.column,
      cell: {
        rawValue: cell.rawValue,
        formula: cell.formula,
        computedValue: cell.computedValue,
        styleId: cell.styleId,
        style: cell.style ?? null,
        numberFormat: cell.numberFormat ?? null,
      },
    })),
  }
}
