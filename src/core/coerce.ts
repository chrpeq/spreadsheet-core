import type { CellValue } from './workbook.js'

/**
 * Spreadsheet numeric text: optional sign, decimal digits with an optional
 * fraction, optional exponent, surrounding whitespace allowed. Deliberately
 * narrower than JavaScript's `Number()`, which also accepts hex (`0x10`),
 * binary, octal, `Infinity` and numeric separators that no spreadsheet reads
 * as a number.
 */
const DECIMAL_TEXT_RE = /^\s*[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?\s*$/

/**
 * Parse text as a spreadsheet number. Returns `null` when the text is not a
 * plain decimal (or scientific) numeral or the value is not finite.
 */
export function parseDecimalText(text: string): number | null {
  if (!DECIMAL_TEXT_RE.test(text)) return null
  const n = Number(text)
  return Number.isFinite(n) ? n : null
}

/**
 * Infer a `CellValue` from a raw user-entered string. Used by an editor's
 * commit path, by CSV import, and by `.xlsx` import for cells whose
 * source-format hint is missing.
 *
 * Rules (deliberately Excel-like, intentionally minimal):
 *
 *   ""            → blank
 *   "TRUE"/"FALSE" (case-insensitive, trimmed) → boolean
 *   "<decimal-number>" (trimmed) → number
 *   otherwise → string (preserving the original raw value, NOT the trimmed
 *               one — leading/trailing whitespace is part of the data)
 *
 * Note: a leading `=` is NOT treated specially here. Formula parsing is the
 * responsibility of the caller (an editor sends `=`-prefixed input to the
 * formula engine before falling back to `parseRawValue`).
 */
export function parseRawValue(raw: string): CellValue {
  if (raw === '') return { kind: 'blank' }
  const trimmed = raw.trim()
  if (trimmed === '') return { kind: 'string', value: raw }
  const upper = trimmed.toUpperCase()
  if (upper === 'TRUE') return { kind: 'boolean', value: true }
  if (upper === 'FALSE') return { kind: 'boolean', value: false }
  const asNumber = parseDecimalText(trimmed)
  if (asNumber !== null) return { kind: 'number', value: asNumber }
  return { kind: 'string', value: raw }
}
