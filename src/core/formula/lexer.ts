import type { Token } from './tokens.js'
import type { CellErrorCode } from '../workbook.js'
import { CELL_ERROR_CODES } from '../workbook.js'
import { FormulaError } from './errors.js'

const SINGLE_CHAR: Record<string, Token['kind']> = {
  '(': 'LPAREN',
  ')': 'RPAREN',
  ',': 'COMMA',
  ':': 'COLON',
  '+': 'PLUS',
  '-': 'MINUS',
  '*': 'STAR',
  '/': 'SLASH',
  '^': 'CARET',
  '&': 'AMP',
  '%': 'PERCENT',
  '=': 'EQ',
}

function isDigit(ch: string): boolean {
  return ch >= '0' && ch <= '9'
}

function isAlpha(ch: string): boolean {
  return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch === '_'
}

function isAlphaNum(ch: string): boolean {
  return isAlpha(ch) || isDigit(ch)
}

/**
 * Tokenises a formula string (with or without a leading "="). Throws
 * `FormulaError` for malformed input (#VALUE!).
 */
export function tokenise(input: string): Token[] {
  const src = input.startsWith('=') ? input.slice(1) : input
  const offset = input.length - src.length
  const tokens: Token[] = []
  let i = 0

  while (i < src.length) {
    const ch = src[i]

    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') {
      i += 1
      continue
    }

    // Errors first — they start with '#'.
    if (ch === '#') {
      let matched: CellErrorCode | null = null
      for (const code of CELL_ERROR_CODES) {
        if (src.startsWith(code, i)) {
          matched = code
          break
        }
      }
      if (!matched) {
        throw new FormulaError('#NAME?', `unknown error token at position ${offset + i}`)
      }
      tokens.push({ kind: 'ERROR', code: matched, start: offset + i, end: offset + i + matched.length })
      i += matched.length
      continue
    }

    // Strings (double-quoted, "" escape).
    if (ch === '"') {
      let j = i + 1
      let value = ''
      while (j < src.length) {
        if (src[j] === '"') {
          if (src[j + 1] === '"') {
            value += '"'
            j += 2
            continue
          }
          break
        }
        value += src[j]
        j += 1
      }
      if (j >= src.length) {
        throw new FormulaError('#VALUE!', `unterminated string starting at ${offset + i}`)
      }
      tokens.push({ kind: 'STRING', value, start: offset + i, end: offset + j + 1 })
      i = j + 1
      continue
    }

    // Numbers (with optional decimal + exponent).
    if (isDigit(ch) || (ch === '.' && isDigit(src[i + 1] ?? ''))) {
      let j = i
      while (j < src.length && isDigit(src[j])) j += 1
      if (src[j] === '.') {
        j += 1
        while (j < src.length && isDigit(src[j])) j += 1
      }
      if (src[j] === 'e' || src[j] === 'E') {
        j += 1
        if (src[j] === '+' || src[j] === '-') j += 1
        while (j < src.length && isDigit(src[j])) j += 1
      }
      const text = src.slice(i, j)
      const value = Number(text)
      if (!Number.isFinite(value)) {
        throw new FormulaError('#NUM!', `invalid number: ${text}`)
      }
      tokens.push({ kind: 'NUMBER', value, start: offset + i, end: offset + j })
      i = j
      continue
    }

    // Two-char operators: <=, >=, <>.
    if (ch === '<' && src[i + 1] === '=') {
      tokens.push({ kind: 'LE', start: offset + i, end: offset + i + 2 })
      i += 2
      continue
    }
    if (ch === '>' && src[i + 1] === '=') {
      tokens.push({ kind: 'GE', start: offset + i, end: offset + i + 2 })
      i += 2
      continue
    }
    if (ch === '<' && src[i + 1] === '>') {
      tokens.push({ kind: 'NE', start: offset + i, end: offset + i + 2 })
      i += 2
      continue
    }
    if (ch === '<') {
      tokens.push({ kind: 'LT', start: offset + i, end: offset + i + 1 })
      i += 1
      continue
    }
    if (ch === '>') {
      tokens.push({ kind: 'GT', start: offset + i, end: offset + i + 1 })
      i += 1
      continue
    }

    // Single-char operators / punctuation.
    if (ch in SINGLE_CHAR) {
      tokens.push({ kind: SINGLE_CHAR[ch] as Token['kind'], start: offset + i, end: offset + i + 1 } as Token)
      i += 1
      continue
    }

    // Identifiers, references, booleans.
    if (isAlpha(ch) || ch === '$' || ch === "'") {
      let j = i

      // Quoted sheet name: 'Sheet name'!A1 — '' inside quotes escapes a
      // literal apostrophe ('It''s here'!B2).
      if (ch === "'") {
        j = i + 1
        while (j < src.length) {
          if (src[j] === "'") {
            if (src[j + 1] === "'") {
              j += 2
              continue
            }
            break
          }
          j += 1
        }
        if (j >= src.length) {
          throw new FormulaError('#NAME?', `unterminated quoted sheet name at ${offset + i}`)
        }
        j += 1 // closing '
        if (src[j] !== '!') {
          throw new FormulaError('#NAME?', `quoted sheet name missing '!' at ${offset + j}`)
        }
        j += 1
        // Now consume the cell address.
        while (j < src.length && (isAlphaNum(src[j]) || src[j] === '$')) j += 1
        const text = src.slice(i, j)
        tokens.push({ kind: 'REF', text, start: offset + i, end: offset + j })
        i = j
        continue
      }

      while (j < src.length && (isAlphaNum(src[j]) || src[j] === '$' || src[j] === '.')) j += 1

      // Possible cross-sheet ref: Sheet1!A1
      if (src[j] === '!') {
        j += 1
        while (j < src.length && (isAlphaNum(src[j]) || src[j] === '$')) j += 1
        const text = src.slice(i, j)
        tokens.push({ kind: 'REF', text, start: offset + i, end: offset + j })
        i = j
        continue
      }

      const text = src.slice(i, j)
      const upper = text.toUpperCase()

      if (upper === 'TRUE' || upper === 'FALSE') {
        tokens.push({ kind: 'BOOL', value: upper === 'TRUE', start: offset + i, end: offset + j })
        i = j
        continue
      }

      // Reference?  A column-label + digit-row pattern (with optional $).
      // Exception: ref-shaped names directly followed by "(" are function
      // calls (LOG10, ATAN2 …) — a real reference can never precede "(".
      let k = j
      while (k < src.length && (src[k] === ' ' || src[k] === '\t')) k += 1
      const isCall = src[k] === '('
      if (!isCall && looksLikeReference(text)) {
        tokens.push({ kind: 'REF', text, start: offset + i, end: offset + j })
        i = j
        continue
      }

      tokens.push({ kind: 'IDENT', text, start: offset + i, end: offset + j })
      i = j
      continue
    }

    throw new FormulaError('#VALUE!', `unexpected character '${ch}' at position ${offset + i}`)
  }

  tokens.push({ kind: 'EOF', start: offset + src.length, end: offset + src.length })
  return tokens
}

const REF_PATTERN = /^\$?[A-Za-z]+\$?\d+$/

function looksLikeReference(text: string): boolean {
  return REF_PATTERN.test(text)
}
