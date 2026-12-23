import type { CellErrorCode } from '../workbook.js'

export class FormulaError extends Error {
  public readonly code: CellErrorCode
  public readonly detail?: string

  constructor(code: CellErrorCode, detail?: string) {
    super(`${code}${detail ? `: ${detail}` : ''}`)
    this.name = 'FormulaError'
    this.code = code
    this.detail = detail
  }
}
