import type { WorkbookModel } from '../../../domain/model.ts'

// Only detached candidates enter this scope. Its synchronous lifetime cannot
// leak across an await, another unit or an unrelated command. Derived results
// are prepared later through the versioned Worker and applied before publish.
const deferred = new WeakSet<WorkbookModel>()
export function pivotRenderingDeferred(workbook: WorkbookModel): boolean { return deferred.has(workbook) }
export function withDeferredPivotRendering<T>(workbook: WorkbookModel, update: () => T): T {
  if (deferred.has(workbook)) return update()
  deferred.add(workbook)
  try { return update() } finally { deferred.delete(workbook) }
}
export function inheritPivotRenderingScope<T>(owner: WorkbookModel, candidate: WorkbookModel, update: () => T): T {
  return deferred.has(owner) ? withDeferredPivotRendering(candidate, update) : update()
}
