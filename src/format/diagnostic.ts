/**
 * Diagnostics emitted during import (CSV, .xlsx, .xwbk).
 *
 * Format importers return a `{ workbook, diagnostics }` shape so the
 * embedder can surface "we couldn't import X" warnings without blocking
 * the whole import. Errors (the import couldn't complete at all) are still
 * thrown — diagnostics are for partial successes and informational notes.
 *
 * Codes are namespaced by source format (`csv.*`, `xlsx.*`, `xwbk.*`) so a
 * consumer can filter or group by source.
 */

export type ImportDiagnosticSeverity = 'info' | 'warn' | 'error'

export type ImportDiagnosticLocation = {
  sheetId?: string
  sheetName?: string
  row?: number
  column?: number
}

export type ImportDiagnostic = {
  code: string
  severity: ImportDiagnosticSeverity
  message: string
  location?: ImportDiagnosticLocation
}

export function makeDiagnostic(
  code: string,
  severity: ImportDiagnosticSeverity,
  message: string,
  location?: ImportDiagnosticLocation,
): ImportDiagnostic {
  return location ? { code, severity, message, location } : { code, severity, message }
}
