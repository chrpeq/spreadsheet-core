import type { CellValue } from './workbook.js'
import { deriveDisplayValue } from './workbook.js'

/**
 * Minimal Excel-like format-string engine.
 *
 * Supports a curated subset of Excel format syntax:
 *
 * - `general`            — default rendering (mirrors `deriveDisplayValue`)
 * - `0`                  — integer, rounded
 * - `0.00`               — fixed-decimal (n digits = count of `0` after `.`)
 * - `#,##0`              — thousands-separated integer
 * - `#,##0.00`           — thousands-separated fixed-decimal
 * - `0%` / `0.00%`       — percent (multiplies by 100, appends `%`)
 * - `$#,##0` / `$#,##0.00` — currency with `$` prefix and thousands separator
 * - `text` / `@`         — passthrough as string
 * - `yyyy-mm-dd`         — ISO date (numeric or string input parsed as ISO)
 * - `dd/mm/yyyy`         — day/month/year
 *
 * Out of scope: section-separated formats (`pos;neg;zero;text`),
 * conditional formats (`[Red]`, `[>100]`), locale-specific separators,
 * scientific notation, fractions, custom date tokens beyond y/m/d.
 */

const FORMAT_PRESET_NAMES = [
  'general',
  'number',
  'number-2dp',
  'thousands',
  'thousands-2dp',
  'percent',
  'percent-2dp',
  'currency',
  'currency-2dp',
  'date',
  'datetime',
  'text',
] as const

export type FormatPresetName = (typeof FORMAT_PRESET_NAMES)[number]

export const FORMAT_PRESETS: Record<FormatPresetName, string> = {
  general: 'general',
  number: '0',
  'number-2dp': '0.00',
  thousands: '#,##0',
  'thousands-2dp': '#,##0.00',
  percent: '0%',
  'percent-2dp': '0.00%',
  currency: '$#,##0',
  'currency-2dp': '$#,##0.00',
  date: 'yyyy-mm-dd',
  datetime: 'yyyy-mm-dd hh:mm:ss',
  text: '@',
}

/**
 * Render a `CellValue` to its display string using the supplied format. If
 * `format` is null/empty/`'general'`, mirrors the existing default display
 * behaviour. Error cells always render their `code` (e.g. `#DIV/0!`)
 * regardless of format — never apply numeric formatting to an error.
 * Blank cells always render as null.
 */
export function formatCellValue(value: CellValue, format: string | null | undefined): string | null {
  if (value.kind === 'blank') return null
  if (value.kind === 'error') return value.code
  if (!format || format === 'general' || format.length === 0) {
    return deriveDisplayValue(value)
  }
  const trimmed = format.trim()
  if (trimmed === '@' || trimmed.toLowerCase() === 'text') {
    return coerceToString(value)
  }
  if (isDateFormat(trimmed)) {
    return formatDate(value, trimmed)
  }
  if (value.kind === 'number') {
    return formatNumber(value.value, trimmed)
  }
  if (value.kind === 'boolean') {
    return value.value ? 'TRUE' : 'FALSE'
  }
  return value.value
}

const ISO_DATE_ONLY_RE = /^\d{4}-\d{2}-\d{2}$/
const ISO_ZONELESS_RE = /^\d{4}-\d{2}-\d{2}[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?$/
const ISO_ZONED_RE = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:\d{2})$/

/**
 * Parse the date strings the engine understands — `yyyy-mm-dd`, a zone-less
 * `yyyy-mm-dd hh:mm[:ss]` / `yyyy-mm-ddThh:mm[:ss]`, or an ISO timestamp with
 * `Z` or an offset. Zone-less text is read as UTC, never as the host's local
 * time, so a formula evaluates identically on every machine. Anything else
 * (including the many formats `new Date(text)` would accept host-dependently)
 * returns null.
 */
export function parseIsoDate(text: string): Date | null {
  const t = text.trim()
  let iso: string
  if (ISO_DATE_ONLY_RE.test(t)) iso = `${t}T00:00:00Z`
  else if (ISO_ZONELESS_RE.test(t)) iso = `${t.replace(' ', 'T')}Z`
  else if (ISO_ZONED_RE.test(t)) iso = t
  else return null
  const d = new Date(iso)
  return Number.isNaN(d.getTime()) ? null : d
}

function coerceToString(value: CellValue): string {
  switch (value.kind) {
    case 'number':
      return String(value.value)
    case 'string':
      return value.value
    case 'boolean':
      return value.value ? 'TRUE' : 'FALSE'
    case 'blank':
      return ''
    case 'error':
      return value.code
  }
}

type NumberFormatSpec = {
  prefix: string
  suffix: string
  thousandsSep: boolean
  decimals: number
  percent: boolean
}

function parseNumberFormat(format: string): NumberFormatSpec | null {
  // Extract a leading currency-style prefix (anything that isn't a digit, #, comma, dot, percent, zero)
  let i = 0
  let prefix = ''
  while (i < format.length && !'0#.,%'.includes(format[i])) {
    prefix += format[i]
    i += 1
  }
  let body = ''
  while (i < format.length && '0#.,%'.includes(format[i])) {
    body += format[i]
    i += 1
  }
  const suffix = format.slice(i)
  if (body.length === 0) return null

  const percent = body.includes('%') || suffix.includes('%')
  const cleanBody = body.replace(/%/g, '')
  const dotIdx = cleanBody.indexOf('.')
  const intPart = dotIdx === -1 ? cleanBody : cleanBody.slice(0, dotIdx)
  const fracPart = dotIdx === -1 ? '' : cleanBody.slice(dotIdx + 1)
  const thousandsSep = intPart.includes(',')
  const decimals = fracPart.replace(/[^0#]/g, '').length
  return { prefix, suffix: suffix.replace(/%/g, ''), thousandsSep, decimals, percent }
}

function formatNumber(value: number, format: string): string {
  if (!Number.isFinite(value)) return String(value)
  const spec = parseNumberFormat(format)
  if (!spec) return String(value)

  let n = spec.percent ? value * 100 : value
  const negative = n < 0
  n = Math.abs(n)

  let rendered: string
  if (spec.decimals > 0) {
    rendered = n.toFixed(spec.decimals)
  } else {
    rendered = String(Math.round(n))
  }

  if (spec.thousandsSep) {
    const [intPart, fracPart] = rendered.split('.')
    const withSep = intPart.replace(/\B(?=(\d{3})+(?!\d))/g, ',')
    rendered = fracPart != null ? `${withSep}.${fracPart}` : withSep
  }

  const sign = negative ? '-' : ''
  const percentSuffix = spec.percent ? '%' : ''
  return `${sign}${spec.prefix}${rendered}${spec.suffix}${percentSuffix}`
}

function isDateFormat(format: string): boolean {
  const lower = format.toLowerCase()
  return (
    lower.includes('yyyy') ||
    lower.includes('yy') ||
    lower.includes('mm') ||
    lower.includes('dd') ||
    (lower.includes('hh') && lower.includes(':'))
  )
}

/**
 * Format a value as a date. Accepts:
 * - string values that `parseIsoDate` reads (`2026-06-07`, `2026-06-07 12:34`,
 *   `2026-06-07T12:34:56Z`)
 * - number values interpreted as Unix epoch milliseconds (Excel serial-number
 *   dates are not supported)
 *
 * Anything that doesn't parse → falls back to the default string rendering.
 */
function formatDate(value: CellValue, format: string): string | null {
  let date: Date | null = null
  if (value.kind === 'string') {
    date = parseIsoDate(value.value)
  } else if (value.kind === 'number' && Number.isFinite(value.value)) {
    // Numbers are epoch milliseconds. Excel serial-number conversion is out
    // of scope; TODAY()/NOW() return ISO strings, which render correctly.
    date = new Date(value.value)
  } else if (value.kind === 'blank') {
    return null
  }
  if (!date) return deriveDisplayValue(value)

  const yyyy = String(date.getUTCFullYear()).padStart(4, '0')
  const yy = yyyy.slice(-2)
  const mm = String(date.getUTCMonth() + 1).padStart(2, '0')
  const dd = String(date.getUTCDate()).padStart(2, '0')
  const hh = String(date.getUTCHours()).padStart(2, '0')
  const mi = String(date.getUTCMinutes()).padStart(2, '0')
  const ss = String(date.getUTCSeconds()).padStart(2, '0')

  return format
    .replace(/yyyy/g, yyyy)
    .replace(/yy/g, yy)
    .replace(/mm(?=:)|(?<=:)mm/g, mi)
    .replace(/mm/g, mm)
    .replace(/dd/g, dd)
    .replace(/hh/g, hh)
    .replace(/ss/g, ss)
}

/**
 * Lightweight validation: returns true if the format string is one we can
 * render. False means we should fall back to `general`.
 */
export function isSupportedFormat(format: string | null | undefined): boolean {
  if (!format || format === 'general') return true
  const trimmed = format.trim()
  if (trimmed === '@' || trimmed.toLowerCase() === 'text') return true
  if (isDateFormat(trimmed)) return true
  return parseNumberFormat(trimmed) !== null
}
