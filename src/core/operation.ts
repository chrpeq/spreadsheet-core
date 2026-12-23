/**
 * The operation log: op types (`operation-types.ts`), `applyOperation` and
 * `replayOperations` (`operation-apply.ts`), and `invertOperation`
 * (`operation-invert.ts`).
 */
export * from './operation-types.js'
export { applyOperation, deduplicateByClientOperationId, replayOperations } from './operation-apply.js'
export { invertOperation } from './operation-invert.js'
