export type CellAddress = {
  row: number
  column: number
}

export type RangeAddress = {
  start: CellAddress
  end: CellAddress
}

export type SheetReference = {
  sheetName: string | null
  address: CellAddress
}

export type SheetRangeReference = {
  sheetName: string | null
  range: RangeAddress
}

const COLUMN_LABEL_PATTERN = /^[A-Z]+$/
const ABSOLUTE_MARKER = '$'

export class AddressError extends Error {
  constructor(message: string) {
    super(message)
    this.name = 'AddressError'
  }
}

export function columnIndexToLabel(index: number): string {
  if (!Number.isInteger(index) || index < 0) {
    throw new AddressError(`Invalid column index: ${index}`)
  }
  let n = index
  let label = ''
  while (true) {
    const remainder = n % 26
    label = String.fromCharCode(65 + remainder) + label
    n = Math.floor(n / 26) - 1
    if (n < 0) break
  }
  return label
}

export function columnLabelToIndex(label: string): number {
  const upper = label.toUpperCase()
  if (!COLUMN_LABEL_PATTERN.test(upper)) {
    throw new AddressError(`Invalid column label: ${label}`)
  }
  let index = 0
  for (let i = 0; i < upper.length; i++) {
    index = index * 26 + (upper.charCodeAt(i) - 64)
  }
  return index - 1
}

const A1_CELL_PATTERN = /^(\$?)([A-Z]+)(\$?)(\d+)$/i

export function parseA1(addr: string): CellAddress {
  const stripped = addr.replaceAll(ABSOLUTE_MARKER, '')
  const match = /^([A-Z]+)(\d+)$/i.exec(stripped)
  if (!match) throw new AddressError(`Invalid A1 address: ${addr}`)
  const column = columnLabelToIndex(match[1])
  const row = Number.parseInt(match[2], 10) - 1
  if (row < 0) throw new AddressError(`Invalid A1 row: ${addr}`)
  return { row, column }
}

export function formatA1(address: CellAddress): string {
  if (!Number.isInteger(address.row) || address.row < 0) {
    throw new AddressError(`Invalid cell row: ${address.row}`)
  }
  return `${columnIndexToLabel(address.column)}${address.row + 1}`
}

export type ParsedA1 = {
  address: CellAddress
  columnAbsolute: boolean
  rowAbsolute: boolean
}

export function parseA1Detailed(addr: string): ParsedA1 {
  const match = A1_CELL_PATTERN.exec(addr)
  if (!match) throw new AddressError(`Invalid A1 address: ${addr}`)
  const columnAbsolute = match[1] === ABSOLUTE_MARKER
  const rowAbsolute = match[3] === ABSOLUTE_MARKER
  const column = columnLabelToIndex(match[2])
  const row = Number.parseInt(match[4], 10) - 1
  if (row < 0) throw new AddressError(`Invalid A1 row: ${addr}`)
  return { address: { row, column }, columnAbsolute, rowAbsolute }
}

export function parseRange(addr: string): RangeAddress {
  const parts = addr.split(':')
  if (parts.length === 1) {
    const cell = parseA1(parts[0])
    return { start: cell, end: cell }
  }
  if (parts.length !== 2) throw new AddressError(`Invalid range: ${addr}`)
  const start = parseA1(parts[0])
  const end = parseA1(parts[1])
  return normalizeRange({ start, end })
}

export function formatRange(range: RangeAddress): string {
  if (range.start.row === range.end.row && range.start.column === range.end.column) {
    return formatA1(range.start)
  }
  return `${formatA1(range.start)}:${formatA1(range.end)}`
}

export function normalizeRange(range: RangeAddress): RangeAddress {
  const startRow = Math.min(range.start.row, range.end.row)
  const endRow = Math.max(range.start.row, range.end.row)
  const startCol = Math.min(range.start.column, range.end.column)
  const endCol = Math.max(range.start.column, range.end.column)
  return {
    start: { row: startRow, column: startCol },
    end: { row: endRow, column: endCol },
  }
}

export function* iterateRange(range: RangeAddress): Generator<CellAddress> {
  const normalized = normalizeRange(range)
  for (let r = normalized.start.row; r <= normalized.end.row; r++) {
    for (let c = normalized.start.column; c <= normalized.end.column; c++) {
      yield { row: r, column: c }
    }
  }
}

export function rangeContains(range: RangeAddress, addr: CellAddress): boolean {
  const n = normalizeRange(range)
  return (
    addr.row >= n.start.row && addr.row <= n.end.row && addr.column >= n.start.column && addr.column <= n.end.column
  )
}

const SHEET_REF_PATTERN = /^(?:'((?:[^']|'')+)'|([A-Za-z_][A-Za-z0-9_]*))!(.+)$/

export function parseSheetReference(ref: string): SheetReference | SheetRangeReference {
  const match = SHEET_REF_PATTERN.exec(ref)
  let sheetName: string | null = null
  let remainder = ref
  if (match) {
    const quoted = match[1]
    const unquoted = match[2]
    sheetName = quoted ? quoted.replaceAll("''", "'") : unquoted
    remainder = match[3]
  }
  if (remainder.includes(':')) {
    return { sheetName, range: parseRange(remainder) }
  }
  return { sheetName, address: parseA1(remainder) }
}

const BARE_SHEET_NAME_PATTERN = /^[A-Za-z_][A-Za-z0-9_]*$/
const CELL_SHAPED_NAME_PATTERN = /^[A-Za-z]{1,3}\d+$/

/**
 * True when `sheetName` can stand unquoted before `!` in formula text: it
 * lexes as one identifier (letter or underscore first, so `2026` is quoted),
 * and it is neither a boolean literal nor shaped like a cell reference.
 */
function sheetNameNeedsQuoting(sheetName: string): boolean {
  if (!BARE_SHEET_NAME_PATTERN.test(sheetName)) return true
  if (CELL_SHAPED_NAME_PATTERN.test(sheetName)) return true
  const upper = sheetName.toUpperCase()
  return upper === 'TRUE' || upper === 'FALSE'
}

/** Sheet name as it appears before `!` in formula text, quoted when needed. */
export function formatSheetNameForFormula(sheetName: string): string {
  if (!sheetNameNeedsQuoting(sheetName)) return sheetName
  return `'${sheetName.replaceAll("'", "''")}'`
}

export function formatSheetReference(sheetName: string | null, body: string): string {
  if (sheetName === null) return body
  return `${formatSheetNameForFormula(sheetName)}!${body}`
}

export type SplitSheetReference = {
  /** Raw text up to and including `!`; '' when the reference is bare. */
  prefix: string
  /** Decoded sheet name (quotes removed, `''` unescaped) or null when bare. */
  sheetName: string | null
  /** The A1 body after `!` (or the whole text when bare). */
  body: string
}

/**
 * Split reference text such as `A1`, `Sheet1!A1` or `'It''s!here'!$B$2`
 * into its sheet prefix and A1 body. A quoted prefix ends at its closing
 * quote, so a sheet name containing `!` splits correctly; an unquoted
 * prefix ends at the first `!`. The lexer and the formula rewriter both use
 * this one rule.
 */
export function splitSheetReference(text: string): SplitSheetReference {
  if (text.startsWith("'")) {
    let i = 1
    while (i < text.length) {
      if (text[i] === "'") {
        if (text[i + 1] === "'") {
          i += 2
          continue
        }
        break
      }
      i += 1
    }
    if (i < text.length && text[i + 1] === '!') {
      return {
        prefix: text.slice(0, i + 2),
        sheetName: text.slice(1, i).replaceAll("''", "'"),
        body: text.slice(i + 2),
      }
    }
    return { prefix: '', sheetName: null, body: text }
  }
  const bang = text.indexOf('!')
  if (bang === -1) return { prefix: '', sheetName: null, body: text }
  return { prefix: text.slice(0, bang + 1), sheetName: text.slice(0, bang), body: text.slice(bang + 1) }
}
