import { expect } from 'vitest'
import { OperationError } from '../../src/core/operation.js'

/**
 * Assert that `apply` is rejected the way `applyOperation` rejects a bad
 * payload: an `OperationError` with code `INVALID_OPERATION`, carrying the
 * model validator's own error class as `cause` when one is named.
 */
export function expectOperationError(
  apply: () => unknown,
  causeClass?: abstract new (...args: never[]) => Error,
): OperationError {
  let thrown: unknown
  try {
    apply()
  } catch (err) {
    thrown = err
  }
  expect(thrown).toBeInstanceOf(OperationError)
  const err = thrown as OperationError
  expect(err.code).toBe('INVALID_OPERATION')
  if (causeClass) expect(err.cause).toBeInstanceOf(causeClass)
  return err
}
