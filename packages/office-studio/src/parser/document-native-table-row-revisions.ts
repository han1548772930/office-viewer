import type { DocumentBlock, DocumentModel } from '../domain/model'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { tableForBlock } from '../features/document/model/document-model'
import { documentRevisionTableBlocks, supportsDocumentTableRowRevision, type DocumentTableRowRevision } from '../features/document/model/document-table-row-revisions'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const list = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const string = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const key = (part: unknown, story: unknown, path: unknown) => JSON.stringify([part, story, path])

export function importedDocumentTableRows(model: DocumentModel, revisions: readonly unknown[]) {
  const owners = new Map<string, { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[] }>()
  const sources = new Set<string>()
  const result = new Map<unknown, { change: DocumentTableRowRevision; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[]; sourceRow: number }>()
  const scopes = [{ blocks: model.blocks, host: undefined }, ...documentStoredBlockHosts(model).filter(entry => entry.host.kind === 'story')]
  for (const { blocks, host } of scopes) for (const block of documentRevisionTableBlocks(blocks)) {
    const ownerRefs = list(block.metadata.sourceRefs ?? record(block.metadata.source).sourceRefs)
    for (const item of ownerRefs) {
      const ref = record(item), source = key(ref.partName, ref.story, ref.nodeId)
      if (sources.has(source)) owners.delete(source)
      else if (typeof ref.partName === 'string' && typeof ref.nodeId === 'string'
        && (host?.kind === 'story' ? ref.story === (host.story.toLowerCase().endsWith('header') ? 'header' : 'footer') : ref.story === 'body')) {
        owners.set(source, { block, host, ownerRefs })
      }
      sources.add(source)
    }
  }
  const pending = new Map<string, unknown[]>(), tableRows = new Map<string, Set<string>>(), rowCounts = new Map<string, number>()
  for (const native of revisions) {
    const revision = record(native)
    const id = string(revision.id), refs = list(revision.sourceRefs).map(record), first = refs[0]
    if (revision.scope !== 'table_row' || revision.kind !== 'insertion' || !id || !first) continue
    const path = string(first.nodeId), match = path && /^(.*)\/row\/(\d+)\/cell\/0$/u.exec(path)
    if (!match || first.offsetEncoding !== 'utf-16') continue
    const owner = owners.get(key(first.partName, first.story, match[1])), rowIndex = Number(match[2])
    if (!owner || !Number.isSafeInteger(rowIndex)) continue
    const table = tableForBlock(owner.block), row = table?.rows[rowIndex]
    if (!table || !row || !supportsDocumentTableRowRevision(owner.block, rowIndex)) continue
    const details = record(record(owner.block.metadata.source).details), rowSource = record(list(record(details.nativeTableProperties).rows)[rowIndex])
    const proof = record(rowSource.insertionRevision)
    if (!string(proof.sourceId) || proof.sourceId !== revision.sourceId
      || string(proof.author) !== string(revision.author) || string(proof.date) !== string(revision.date)
      || refs.length !== list(rowSource.cells).length || !refs.every((ref, i) => ref.partName === first.partName && ref.story === first.story
        && ref.nodeId === `${match[1]}/row/${rowIndex}/cell/${i}` && ref.offsetEncoding === 'utf-16' && ref.start == null && ref.end == null)) continue
    const change: DocumentTableRowRevision = { id, kind: 'insertion', tableId: owner.block.id, rowId: row.id, author: string(revision.author) ?? '',
      date: string(revision.date), sourceAuthorId: string(proof.sourceAuthorId) }
    const rowKey = JSON.stringify([change.tableId, change.rowId]), matches = pending.get(rowKey) ?? []
    matches.push(native); pending.set(rowKey, matches)
    const covered = tableRows.get(change.tableId) ?? new Set<string>()
    covered.add(change.rowId); tableRows.set(change.tableId, covered)
    rowCounts.set(change.tableId, table.rows.length)
    result.set(native, { change, host: owner.host, ownerRefs: owner.ownerRefs, sourceRow: rowIndex })
  }
  for (const matches of pending.values()) if (matches.length !== 1) for (const native of matches) result.delete(native)
  for (const [native, { change }] of result) {
    // A group that refers to every live row needs whole-table ownership.
    if (tableRows.get(change.tableId)?.size === rowCounts.get(change.tableId)) result.delete(native)
  }
  return result
}
