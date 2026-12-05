import type { DocumentModel, WorkbookModel } from '../../domain/model'
import { cloneSyncValue, syncRecord, type SyncValue, type SyncRecord } from './office-server-protocol'

/** Interaction and savepoint flags stay local. Derived author caches remain in
 * the snapshot so Office export uses one confirmed model and one engine. */
export function canonicalSyncContent(model: WorkbookModel | DocumentModel | SyncRecord): SyncRecord {
  const result = cloneSyncValue(model); syncRecord(result)
  delete result.modified
  if (result.kind === 'workbook') { delete result.activeSheetId; identifySheetThreadOwners(result) }
  else if (result.metadata && typeof result.metadata === 'object' && !Array.isArray(result.metadata)) {
    delete result.metadata.documentZoomRatio
    if (!Object.keys(result.metadata).length) delete result.metadata
  }
  return result
}

const record = (value: SyncValue | undefined): value is SyncRecord => !!value && typeof value === 'object' && !Array.isArray(value)
const threadId = /^(?:\{([a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12})\}|([a-f0-9]{8}(?:-[a-f0-9]{4}){3}-[a-f0-9]{12}))$/i

function officeMessageId(value: SyncValue | undefined): string | undefined {
  if (typeof value !== 'string') return undefined
  const match = threadId.exec(value), id = match?.[1] ?? match?.[2]
  return id ? `{${id.toUpperCase()}}` : undefined
}
const ownerId = (id: string) => `sheet-thread:${id.slice(1, -1).toLowerCase()}`
const wireOwner = (value: SyncValue): string => record(value) && typeof value.id === 'string' ? value.id : ''

/** Worksheet threads are a set of anchored authors. Only replies have
 * authored list order; ordering threads by identity avoids spurious wire moves when an axis changes. */
function identifySheetThreadOwners(model: SyncRecord): void {
  if (model.kind !== 'workbook' || !Array.isArray(model.sheets)) return
  for (const sheet of model.sheets) {
    if (!record(sheet)) continue
    sheet.cellThreads ??= []
    if (!Array.isArray(sheet.cellThreads)) continue
    for (const item of sheet.cellThreads) {
      if (!record(item) || !record(item.root)) continue
      const id = officeMessageId(item.root.id)
      if (!id) continue
      item.id ??= ownerId(id)
      item.root.id = id
      item.replies ??= []
      if (Array.isArray(item.replies)) for (const reply of item.replies) if (record(reply)) {
        const replyId = officeMessageId(reply.id)
        if (replyId) reply.id = replyId
      }
    }
    sheet.cellThreads.sort((left, right) => wireOwner(left) < wireOwner(right) ? -1 : wireOwner(left) > wireOwner(right) ? 1 : 0)
  }
}

/** Accept the original wire shape without treating the migration as an edit. */
export function withSheetThreadSyncIdentities(model: SyncRecord): SyncRecord {
  if (model.kind !== 'workbook' || !Array.isArray(model.sheets) || !model.sheets.some(sheet => record(sheet)
    && (sheet.cellThreads === undefined || Array.isArray(sheet.cellThreads) && sheet.cellThreads.some((item, index, list) => record(item)
      && (item.id === undefined || item.replies === undefined || index > 0 && wireOwner(list[index - 1]!) > wireOwner(item)
        || record(item.root) && officeMessageId(item.root.id) !== item.root.id
        || Array.isArray(item.replies) && item.replies.some(reply => record(reply) && officeMessageId(reply.id) !== reply.id)))))) return model
  const result = cloneSyncValue(model); syncRecord(result)
  identifySheetThreadOwners(result)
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
