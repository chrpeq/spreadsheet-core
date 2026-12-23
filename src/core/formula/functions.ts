import type { CellValue } from '../workbook.js'
import type { ArgValue, EvalContext } from './evaluator.js'
import { AGGREGATE_FUNCTIONS } from './functions-aggregate.js'
import { CONDITIONAL_FUNCTIONS } from './functions-conditional.js'
import { DATE_FUNCTIONS } from './functions-date.js'
import { FINANCIAL_FUNCTIONS } from './functions-financial.js'
import { LOGICAL_FUNCTIONS } from './functions-logical.js'
import { LOOKUP_FUNCTIONS } from './functions-lookup.js'
import { MATH_FUNCTIONS } from './functions-math.js'
import { STATISTICAL_FUNCTIONS } from './functions-statistical.js'
import { TEXT_FUNCTIONS } from './functions-text.js'

/**
 * How the evaluator prepares a function's arguments:
 * - `eager`: each argument evaluated to a scalar (a range gives its top-left cell);
 * - `spreadRanges`: range arguments flattened to a value list;
 * - `rangeAware`: range arguments kept two-dimensional (VLOOKUP, INDEX);
 * - `lazy`: like `spreadRanges`, but an argument's error is passed in as a
 *   value instead of failing the call (IFERROR).
 */
export type ArgEvalMode = 'eager' | 'spreadRanges' | 'rangeAware' | 'lazy'

export type FunctionDefinition = {
  name: string
  argMode: ArgEvalMode
  impl: (args: ArgValue[], context: EvalContext) => CellValue
}

/** Every function the evaluator knows, by upper-case name. */
export const FUNCTION_REGISTRY: Record<string, FunctionDefinition> = {
  ...AGGREGATE_FUNCTIONS,
  ...CONDITIONAL_FUNCTIONS,
  ...LOGICAL_FUNCTIONS,
  ...LOOKUP_FUNCTIONS,
  ...TEXT_FUNCTIONS,
  ...DATE_FUNCTIONS,
  ...MATH_FUNCTIONS,
  ...STATISTICAL_FUNCTIONS,
  ...FINANCIAL_FUNCTIONS,
}

export const FUNCTION_NAMES: readonly string[] = Object.keys(FUNCTION_REGISTRY)
