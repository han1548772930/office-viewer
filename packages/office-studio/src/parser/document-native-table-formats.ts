import type { DocumentModel } from '../domain/model'
import { equivalentModelData } from '../platform/commands/model-equivalence'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { tableForBlock } from '../features/document/model/document-model'
import { documentTableFormatSnapshot, type DocumentTableFormatRevision } from '../features/document/model/document-table-format-revisions'
import { documentRevisionTableBlocks } from '../features/document/model/document-table-row-revisions'
import { normalizePreviousTableProperties } from './documentTables'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const array = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const text = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const ownerKey = (ref: Record<string, unknown>) => JSON.stringify([ref.partName, ref.story, ref.nodeId])

export function importedDocumentTableFormats(model: DocumentModel, revisions: readonly unknown[]) {
  const candidates = new Map<string, unknown[]>()
  for (const native of revisions) {
    const revision = record(native), refs = array(revision.sourceRefs), ref = record(refs[0])
    if (revision.kind !== 'formatting' || revision.scope !== 'table' || refs.length !== 1
      || ref.offsetEncoding !== 'utf-16' || ref.start != null || ref.end != null || !text(ref.nodeId)) continue
    const key = ownerKey(ref), previous = candidates.get(key) ?? []
    previous.push(native); candidates.set(key, previous)
  }
  const result = new Map<unknown, { change: DocumentTableFormatRevision; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[] }>()
  const scopes = [{ blocks: model.blocks, host: undefined }, ...documentStoredBlockHosts(model).filter(entry => entry.host.kind === 'story')]
  for (const { blocks, host } of scopes) for (const block of documentRevisionTableBlocks(blocks)) {
    const table = tableForBlock(block)
    const refs = array(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
    const proof = record(record(record(record(block.metadata.source).details).nativeTableProperties).formatRevision)
    if (!table || proof.version !== 1) continue
    const matches = refs.flatMap(ref => candidates.get(ownerKey(record(ref))) ?? [])
    const native = matches[0], revision = record(native), id = text(revision.id)
    if (matches.length !== 1 || !id || proof.sourceId !== revision.sourceId || text(proof.author) !== text(revision.author)
      || text(proof.date) !== text(revision.date) || !equivalentModelData(proof.properties, revision.properties)) continue
    const before = documentTableFormatSnapshot(normalizePreviousTableProperties(proof.prior, table))
    result.set(native, { host, ownerRefs: refs, change: { id, tableId: block.id, kind: 'formatting', before,
      author: text(revision.author) ?? '', date: text(revision.date), sourceAuthorId: text(proof.sourceAuthorId) } })
  }
  return result
}
