import type { DocumentModel, WorkbookModel } from '../../domain/model'
import { cloneSyncValue, syncRecord, type SyncRecord } from './office-server-protocol'

/** Interaction and savepoint flags stay local. Derived author caches remain in
 * the snapshot so Office export uses one confirmed model and one engine. */
export function canonicalSyncContent(model: WorkbookModel | DocumentModel | SyncRecord): SyncRecord {
  const result = cloneSyncValue(model); syncRecord(result)
  delete result.modified
  if (result.kind === 'workbook') delete result.activeSheetId
  else if (result.metadata && typeof result.metadata === 'object' && !Array.isArray(result.metadata)) {
    delete result.metadata.documentZoomRatio
    if (!Object.keys(result.metadata).length) delete result.metadata
  }
  return result
}
