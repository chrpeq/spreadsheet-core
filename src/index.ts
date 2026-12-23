/**
 * Core entry point: the workbook model, formula engine, dependency graph,
 * operation log, snapshot serialisation and undo helpers. Imports nothing
 * outside this package. File formats live in the `./csv`, `./xlsx` and
 * `./xwbk` sub-entries so that a host which needs none of them installs
 * no third-party code.
 *
 * Exports are listed by name: everything here is supported API; the
 * modules' other exports are internal.
 */

// Addresses
export type { CellAddress, RangeAddress } from './core/address.js'
export {
  AddressError,
  columnIndexToLabel,
  columnLabelToIndex,
  formatA1,
  formatRange,
  formatSheetNameForFormula,
  parseA1,
  parseRange,
} from './core/address.js'

// Workbook model
export type {
  Cell,
  CellErrorCode,
  CellStyle,
  CellValue,
  CellValueType,
  NamedRange,
  NamedRangeSpan,
  ProtectedRange,
  Sheet,
  SheetMeta,
  SheetSizing,
  Workbook,
  WorkbookMeta,
} from './core/workbook.js'
export {
  assertCellStyle,
  assertCellValue,
  assertNamedRange,
  assertProtectedRanges,
  CELL_ERROR_CODES,
  clearCell,
  createBlankCell,
  createWorkbook,
  CURRENT_FORMAT_VERSION,
  DEFAULT_COLUMN_COUNT,
  DEFAULT_COLUMN_WIDTH_PX,
  DEFAULT_ROW_COUNT,
  DEFAULT_ROW_HEIGHT_PX,
  deriveDisplayValue,
  findNamedRange,
  findSheetByName,
  getCell,
  getSheet,
  isCellProtected,
  isValidNamedRangeName,
  MAX_COLUMN_WIDTH_PX,
  MAX_FONT_SIZE_PX,
  MAX_NAMED_RANGES_PER_WORKBOOK,
  MAX_PROTECTED_RANGES_PER_SHEET,
  MAX_ROW_HEIGHT_PX,
  MIN_COLUMN_WIDTH_PX,
  MIN_FONT_SIZE_PX,
  MIN_ROW_HEIGHT_PX,
  resolveNamedRangeSpan,
  setCell,
  WorkbookError,
} from './core/workbook.js'
export { parseRawValue } from './core/coerce.js'
export type { FormatPresetName } from './core/format.js'
export { FORMAT_PRESETS, formatCellValue, isSupportedFormat, parseIsoDate } from './core/format.js'

// Operations, recalculation, undo
export type {
  AppendResult,
  CellPayload,
  ClearCellOp,
  ClearRangeOp,
  CreateSheetOp,
  CreateSnapshotOp,
  CreateWorkbookOp,
  DeleteColumnOp,
  DeleteRowOp,
  DeleteSheetOp,
  HiddenEntry,
  InsertColumnOp,
  InsertRowOp,
  MoveSheetOp,
  Operation,
  OperationErrorCode,
  OperationOf,
  OperationType,
  PasteRangeOp,
  RedoOp,
  RefLossEntry,
  RenameSheetOp,
  RenameWorkbookOp,
  ResizeColumnOp,
  ResizeRowOp,
  RestoreSnapshotOp,
  SetCellFormatOp,
  SetCellStyleOp,
  SetCellValueOp,
  SetColumnHiddenOp,
  SetColumnWidthOp,
  SetFrozenOp,
  SetNamedRangeOp,
  SetProtectedRangesOp,
  SetRowHeightOp,
  SetRowHiddenOp,
  SheetRestorePayload,
  StructuralRestore,
  UndoOp,
} from './core/operation.js'
export {
  applyOperation,
  deduplicateByClientOperationId,
  invertOperation,
  OPERATION_TYPES,
  OperationError,
  replayOperations,
} from './core/operation.js'
export { recalculateAllFormulas } from './core/full-recalc.js'
export type { ApplyWithRecalcResult, ParseFormulaFn, RecalcContext, RecalcUpdate } from './core/recalc.js'
export { applyOperationWithRecalc, buildDependencyGraph, recomputeAffectedCells } from './core/recalc.js'
export { captureDeleteState, captureSheetState } from './core/capture.js'
export { rebuildUndoStacks } from './core/undo-log.js'

// Snapshots
export type {
  CellSnapshot,
  LegacyWorkbookSnapshot,
  ReadableWorkbookSnapshot,
  SheetSnapshot,
  WorkbookSnapshot,
} from './core/serialize.js'
export {
  deserializeWorkbook,
  LEGACY_WORKBOOK_SNAPSHOT_SCHEMA,
  LEGACY_WORKBOOK_SNAPSHOT_SCHEMA_VERSION,
  SerializeError,
  serializeWorkbook,
  upgradeSnapshot,
  validateSnapshot,
  WORKBOOK_SNAPSHOT_SCHEMA,
  WORKBOOK_SNAPSHOT_SCHEMA_VERSION,
  workbookFromJson,
  workbookToJson,
} from './core/serialize.js'

// Formula engine
export type {
  FormulaBinaryOp,
  FormulaErrorNode,
  FormulaFunctionCall,
  FormulaLiteral,
  FormulaName,
  FormulaNode,
  FormulaRange,
  FormulaReference,
  FormulaUnaryOp,
} from './core/formula/ast.js'
export type { Token, TokenKind } from './core/formula/tokens.js'
export { tokenise } from './core/formula/lexer.js'
export { parse } from './core/formula/parser.js'
export type { ArgValue, EvalContext, RangeArg } from './core/formula/evaluator.js'
export { evaluate } from './core/formula/evaluator.js'
export { FormulaError } from './core/formula/errors.js'
export type { ArgEvalMode, FunctionDefinition } from './core/formula/functions.js'
export { FUNCTION_NAMES, FUNCTION_REGISTRY } from './core/formula/functions.js'
export type { CellRef, CellRefKey } from './core/formula/dependency.js'
export { cellRefKey, collectRecalcOrder, DependencyGraph, extractReferences } from './core/formula/dependency.js'
export type { ShiftSpec, SpanShift } from './core/formula/rewrite.js'
export { rewriteSheetNameInFormula, shiftReferencesInFormula, shiftSpan } from './core/formula/rewrite.js'
export { MAX_RANGE_CELLS, MAX_REFERENCE_COLUMNS, MAX_REFERENCE_ROWS } from './core/formula/limits.js'

export { PACKAGE_VERSION } from './version.js'
