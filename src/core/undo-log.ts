import type { Operation } from './operation.js'
import { invertOperation } from './operation.js'

/**
 * Rebuild an actor's undo/redo stacks from the persisted operation log, so
 * undo survives a reload.
 *
 * Log conventions the op builder must follow:
 *  - An undo emits [inverseOp, UNDO marker] in one batch; the marker's
 *    `targetOperationId` names the ORIGINAL op. The inverse op sits at
 *    `marker.sequence - 1` and is undo machinery, not a user action.
 *  - A redo emits [replayClone, REDO marker] the same way.
 *  - Only the current actor's ops belong on their stacks; another user's
 *    edits are never undoable from this session.
 *  - Any fresh user action clears the redo stack (standard semantics).
 */
export function rebuildUndoStacks(
  log: Operation[],
  actorId: string,
): { undoStack: Operation[]; redoStack: Operation[] } {
  const sorted = [...log].sort((a, b) => a.sequence - b.sequence)

  // Machinery ops: the op immediately preceding an UNDO/REDO marker in the
  // same batch (inverse or replay clone). Identified by sequence adjacency.
  const machinerySequences = new Set<number>()
  for (const op of sorted) {
    if (op.operationType === 'UNDO' || op.operationType === 'REDO') {
      machinerySequences.add(op.sequence - 1)
    }
  }

  const byId = new Map<string, Operation>()
  for (const op of sorted) byId.set(op.operationId, op)

  let undoStack: Operation[] = []
  let redoStack: Operation[] = []

  for (const op of sorted) {
    if (op.operationType === 'UNDO') {
      if (op.actorId !== actorId) continue
      const target = byId.get((op.payload as { targetOperationId: string }).targetOperationId)
      if (!target) continue // target outside the fetched window
      undoStack = undoStack.filter((o) => o.operationId !== target.operationId)
      redoStack = [...redoStack, target]
      continue
    }
    if (op.operationType === 'REDO') {
      if (op.actorId !== actorId) continue
      const target = byId.get((op.payload as { targetOperationId: string }).targetOperationId)
      if (!target) continue
      redoStack = redoStack.filter((o) => o.operationId !== target.operationId)
      undoStack = [...undoStack, target]
      continue
    }
    // Derived ops (recalc fan-out, inverse/replay machinery, import riders)
    // are not user gestures — never stack candidates. The sequence-adjacency
    // check remains as a fallback for legacy log entries written before the
    // flag existed.
    if ((op.payload as { derived?: boolean }).derived === true) continue
    if (machinerySequences.has(op.sequence)) continue
    if (op.actorId !== actorId) continue
    if (invertOperation(op) === null) continue
    undoStack = [...undoStack, op]
    redoStack = []
  }

  return { undoStack, redoStack }
}
