import { FormulaError } from './errors.js'

/**
 * Bounds on what a formula may reference.
 *
 * Range arguments are expanded cell by cell — into dependency edges and into
 * argument arrays — so evaluation cost is linear in the cells a range spans,
 * whether or not they hold data. Without a bound, one short formula such as
 * `=SUM(A1:ZZ99999999)` asks for billions of cells and exhausts memory.
 * References outside Excel's grid are rejected as `#REF!`, as Excel does; a
 * range larger than one full Excel column is rejected as `#NUM!`.
 */
export const MAX_REFERENCE_ROWS = 1_048_576
export const MAX_REFERENCE_COLUMNS = 16_384
export const MAX_RANGE_CELLS = 1_048_576

export function assertReferenceInGrid(row: number, column: number, text: string): void {
  if (row >= MAX_REFERENCE_ROWS || column >= MAX_REFERENCE_COLUMNS) {
    throw new FormulaError(
      '#REF!',
      `reference ${text} is outside the ${MAX_REFERENCE_ROWS}-row × ${MAX_REFERENCE_COLUMNS}-column grid`,
    )
  }
}

export function rangeCellCount(span: {
  startRow: number
  endRow: number
  startColumn: number
  endColumn: number
}): number {
  return (span.endRow - span.startRow + 1) * (span.endColumn - span.startColumn + 1)
}

export function assertRangeWithinLimit(
  span: { startRow: number; endRow: number; startColumn: number; endColumn: number },
  label: string,
): void {
  const cells = rangeCellCount(span)
  if (cells > MAX_RANGE_CELLS) {
    throw new FormulaError('#NUM!', `${label} spans ${cells} cells; a range may span at most ${MAX_RANGE_CELLS}`)
  }
}
