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

/** Restore only local view/savepoint fields before the ordinary author input
 * boundary. A confirmed internal workbook must not be reinterpreted as a public
 * cell snapshot merely because its transient fields were omitted in transport. */
export function synchronizedModelInput(model: SyncRecord, activeSheetId?: string): SyncRecord {
  const input: SyncRecord = { ...model, modified: false }
  if (input.kind === 'workbook' && Array.isArray(input.sheets)) {
    const ids = input.sheets.flatMap(sheet => sheet && typeof sheet === 'object' && !Array.isArray(sheet)
      && typeof sheet.id === 'string' ? [sheet.id] : [])
    if (ids.length) input.activeSheetId = activeSheetId && ids.includes(activeSheetId) ? activeSheetId : ids[0]!
  }
  return input
}
