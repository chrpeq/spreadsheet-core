import type { CellErrorCode } from '../workbook.js'

export type TokenKind =
  | 'NUMBER'
  | 'STRING'
  | 'BOOL'
  | 'IDENT'
  | 'REF'
  | 'LPAREN'
  | 'RPAREN'
  | 'COMMA'
  | 'COLON'
  | 'PLUS'
  | 'MINUS'
  | 'STAR'
  | 'SLASH'
  | 'CARET'
  | 'AMP'
  | 'PERCENT'
  | 'EQ'
  | 'LT'
  | 'GT'
  | 'LE'
  | 'GE'
  | 'NE'
  | 'ERROR'
  | 'EOF'

export type Token =
  | { kind: 'NUMBER'; value: number; start: number; end: number }
  | { kind: 'STRING'; value: string; start: number; end: number }
  | { kind: 'BOOL'; value: boolean; start: number; end: number }
  | { kind: 'IDENT'; text: string; start: number; end: number }
  | { kind: 'REF'; text: string; start: number; end: number }
  | { kind: 'ERROR'; code: CellErrorCode; start: number; end: number }
  | {
      kind:
        | 'LPAREN'
        | 'RPAREN'
        | 'COMMA'
        | 'COLON'
        | 'PLUS'
        | 'MINUS'
        | 'STAR'
        | 'SLASH'
        | 'CARET'
        | 'AMP'
        | 'PERCENT'
        | 'EQ'
        | 'LT'
        | 'GT'
        | 'LE'
        | 'GE'
        | 'NE'
        | 'EOF'
      start: number
      end: number
    }
