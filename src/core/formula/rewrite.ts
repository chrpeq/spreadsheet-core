import { tokenise } from './lexer.js'
import type { Token } from './tokens.js'
import { columnIndexToLabel, columnLabelToIndex, formatSheetNameForFormula, splitSheetReference } from '../address.js'

/**
 * Formula-text rewriting.
 *
 * Two structural concerns require rewriting stored formula text:
 *  - RENAME_SHEET: `=Sheet2!A1` / `='Old name'!A1` must follow the new name.
 *  - INSERT/DELETE row/column: `=A5` becomes `=A6` when a row is inserted
 *    above; references into a deleted band become `#REF!`; range endpoints
 *    expand/contract.
 *
 * Both operate on the lexer's offset-carrying tokens and splice the original
 * text, so spacing, casing, function names, and string literals are
 * preserved byte-for-byte outside the rewritten references. Both return
 * `null` when the formula is unchanged so callers can skip cell writes.
 *
 * The endpoint shifter (`shiftSpan`) is exported for reuse by named-range
 * definitions, which shift under the same rules.
 */

type RefToken = Extract<Token, { kind: 'REF' }>

type ParsedBody = {
  columnAbs: boolean
  column: number
  rowAbs: boolean
  row: number
}

const BODY_RE = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/

function parseBody(body: string): ParsedBody | null {
  const m = BODY_RE.exec(body)
  if (!m) return null
  return {
    columnAbs: m[1] === '$',
    column: columnLabelToIndex(m[2].toUpperCase()),
    rowAbs: m[3] === '$',
    row: Number.parseInt(m[4], 10) - 1,
  }
}

function formatBody(parsed: ParsedBody): string {
  return `${parsed.columnAbs ? '$' : ''}${columnIndexToLabel(parsed.column)}${parsed.rowAbs ? '$' : ''}${parsed.row + 1}`
}

type Splice = { start: number; end: number; replacement: string }

function applySplices(text: string, splices: Splice[]): string {
  let out = text
  for (const splice of [...splices].sort((a, b) => b.start - a.start)) {
    out = out.slice(0, splice.start) + splice.replacement + out.slice(splice.end)
  }
  return out
}

function lexFormula(formula: string): { tokens: Token[]; offset: number } | null {
  // Stored formulas carry the leading '='; the lexer offsets tokens relative
  // to the input we hand it, so strip and remember.
  const offset = formula.startsWith('=') ? 1 : 0
  try {
    return { tokens: tokenise(formula.slice(offset)), offset }
  } catch {
    // Unparseable text (already-broken formula) — leave untouched.
    return null
  }
}

/**
 * Rewrite sheet-qualified references after a sheet rename. Returns the new
 * formula text, or null when nothing referenced the renamed sheet.
 */
export function rewriteSheetNameInFormula(formula: string, oldName: string, newName: string): string | null {
  const lexed = lexFormula(formula)
  if (!lexed) return null
  const splices: Splice[] = []
  for (const token of lexed.tokens) {
    if (token.kind !== 'REF') continue
    const { prefix, sheetName, body } = splitSheetReference(token.text)
    if (prefix === '' || sheetName === null) continue
    if (sheetName.toLowerCase() !== oldName.toLowerCase()) continue
    splices.push({
      start: token.start + lexed.offset,
      end: token.end + lexed.offset,
      replacement: `${formatSheetNameForFormula(newName)}!${body}`,
    })
  }
  if (splices.length === 0) return null
  return applySplices(formula, splices)
}

export type ShiftSpec = {
  /** Name of the sheet whose rows/columns moved. */
  targetSheetName: string
  /** Name of the sheet that owns the formula (resolves bare refs). */
  hostSheetName: string
  axis: 'row' | 'column'
  kind: 'insert' | 'delete'
  /** First affected index (0-based). */
  index: number
  count: number
}

export type SpanShift = { kind: 'unchanged' } | { kind: 'shifted'; start: number; end: number } | { kind: 'deleted' }

/**
 * Shift a 1-D span [start..end] (inclusive, 0-based) for an insert/delete of
 * `count` at `index`. Exported for named-range definitions.
 */
export function shiftSpan(
  start: number,
  end: number,
  kind: 'insert' | 'delete',
  index: number,
  count: number,
): SpanShift {
  if (kind === 'insert') {
    if (end < index) return { kind: 'unchanged' }
    if (start >= index) return { kind: 'shifted', start: start + count, end: end + count }
    return { kind: 'shifted', start, end: end + count } // band inside span: expand
  }
  const bandEnd = index + count - 1
  if (end < index) return { kind: 'unchanged' }
  if (start > bandEnd) return { kind: 'shifted', start: start - count, end: end - count }
  if (start >= index && end <= bandEnd) return { kind: 'deleted' }
  if (start < index && end <= bandEnd) {
    // Tail of the span deleted: clamp end to just above the band.
    return { kind: 'shifted', start, end: index - 1 }
  }
  if (start >= index) {
    // Head of the span deleted: remainder starts at the band position.
    return { kind: 'shifted', start: index, end: end - count }
  }
  // Band strictly inside the span: contract by the deleted count.
  return { kind: 'shifted', start, end: end - count }
}

/**
 * Rewrite cell/range references after a row/column insert or delete.
 * Returns the new formula text, or null when unchanged. References fully
 * inside a deleted band become `#REF!`.
 */
export function shiftReferencesInFormula(formula: string, spec: ShiftSpec): string | null {
  return shiftReferencesWithLoss(formula, spec)?.text ?? null
}

/**
 * `shiftReferencesInFormula` that also reports whether the rewrite turned a
 * reference into `#REF!` — the signal a delete capture needs, which the
 * output text alone cannot give (the formula may contain the text `#REF!`
 * already, for example inside a string literal).
 */
export function shiftReferencesWithLoss(
  formula: string,
  spec: ShiftSpec,
): { text: string; lostReference: boolean } | null {
  const lexed = lexFormula(formula)
  if (!lexed) return null
  const { tokens, offset } = lexed
  const splices: Splice[] = []
  let lostReference = false

  const applies = (sheetName: string | null): boolean => {
    const effective = sheetName ?? spec.hostSheetName
    return effective.toLowerCase() === spec.targetSheetName.toLowerCase()
  }

  const coord = (p: ParsedBody): number => (spec.axis === 'row' ? p.row : p.column)
  const withCoord = (p: ParsedBody, value: number): ParsedBody =>
    spec.axis === 'row' ? { ...p, row: value } : { ...p, column: value }

  for (let i = 0; i < tokens.length; i++) {
    const token = tokens[i]
    if (token.kind !== 'REF') continue

    // Range form: REF COLON REF — treat the pair as one span.
    const colonTok = tokens[i + 1]
    const endTok = tokens[i + 2]
    const isRange = colonTok?.kind === 'COLON' && endTok?.kind === 'REF'

    const startRef = splitSheetReference(token.text)
    const startBody = parseBody(startRef.body)
    if (!startBody) continue
    if (!applies(startRef.sheetName)) {
      if (isRange) i += 2
      continue
    }

    if (isRange) {
      const endRef = splitSheetReference((endTok as RefToken).text)
      const endBody = parseBody(endRef.body)
      i += 2
      if (!endBody) continue
      const lo = Math.min(coord(startBody), coord(endBody))
      const hi = Math.max(coord(startBody), coord(endBody))
      const shifted = shiftSpan(lo, hi, spec.kind, spec.index, spec.count)
      if (shifted.kind === 'unchanged') continue
      const spliceStart = token.start + offset
      const spliceEnd = (endTok as RefToken).end + offset
      if (shifted.kind === 'deleted') {
        splices.push({ start: spliceStart, end: spliceEnd, replacement: '#REF!' })
        lostReference = true
        continue
      }
      const startLow = coord(startBody) <= coord(endBody)
      const newStart = withCoord(startBody, startLow ? shifted.start : shifted.end)
      const newEnd = withCoord(endBody, startLow ? shifted.end : shifted.start)
      splices.push({
        start: spliceStart,
        end: spliceEnd,
        replacement: `${startRef.prefix}${formatBody(newStart)}:${endRef.prefix}${formatBody(newEnd)}`,
      })
      continue
    }

    // Single cell reference.
    const value = coord(startBody)
    const shifted = shiftSpan(value, value, spec.kind, spec.index, spec.count)
    if (shifted.kind === 'unchanged') continue
    const spliceStart = token.start + offset
    const spliceEnd = token.end + offset
    if (shifted.kind === 'deleted') {
      splices.push({ start: spliceStart, end: spliceEnd, replacement: '#REF!' })
      lostReference = true
      continue
    }
    splices.push({
      start: spliceStart,
      end: spliceEnd,
      replacement: `${startRef.prefix}${formatBody(withCoord(startBody, shifted.start))}`,
    })
  }

  if (splices.length === 0) return null
  return { text: applySplices(formula, splices), lostReference }
}
