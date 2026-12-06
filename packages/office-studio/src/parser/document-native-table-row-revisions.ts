import type { DocumentBlock, DocumentModel } from '../domain/model'
import { documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { tableForBlock } from '../features/document/model/document-model'
import { documentRevisionTableBlocks, supportsDocumentTableRowRevision, validateDocumentArchivedTableRow,
  type DocumentTableRowRevision } from '../features/document/model/document-table-row-revisions'
import { normalizeDocumentTable } from './documentTables'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const list = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const string = (value: unknown): string | undefined => typeof value === 'string' ? value : undefined
const key = (part: unknown, story: unknown, path: unknown) => JSON.stringify([part, story, path])

export function importedDocumentTableRows(model: DocumentModel, revisions: readonly unknown[],
  normalizeBlock?: (block: unknown, id: string) => DocumentBlock) {
  const owners = new Map<string, { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[] }>()
  const sources = new Set<string>()
  const result = new Map<unknown, { change: DocumentTableRowRevision; host?: DocumentAuxiliaryBlockHost; ownerRefs: unknown[]; sourceRow: number; cellTexts?: unknown[] }>()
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
    const kind = revision.kind
    if (revision.scope !== 'table_row' || kind !== 'insertion' && kind !== 'deletion' || !id || !first) continue
    const path = string(first.nodeId), match = path && /^(.*)\/row\/(\d+)\/cell\/0$/u.exec(path)
    if (first.offsetEncoding !== 'utf-16' || first.start != null || first.end != null) continue
    const tablePath = kind === 'deletion' ? path : match?.[1]
    const owner = tablePath && owners.get(key(first.partName, first.story, tablePath))
    const table = owner && tableForBlock(owner.block)
    if (!owner || !table) continue
    const details = record(record(owner.block.metadata.source).details), nativeTable = record(details.nativeTableProperties)
    const common = { id, tableId: owner.block.id, author: string(revision.author) ?? '', date: string(revision.date) }
    let change: DocumentTableRowRevision, sourceRow: number, cellTexts: unknown[] | undefined
    if (kind === 'insertion') {
      sourceRow = Number(match?.[2])
      const row = table.rows[sourceRow], rowSource = record(list(nativeTable.rows)[sourceRow]), proof = record(rowSource.insertionRevision)
      if (!row || !Number.isSafeInteger(sourceRow) || !supportsDocumentTableRowRevision(owner.block, sourceRow)
        || !matchesMarker(proof, revision) || refs.length !== list(rowSource.cells).length
        || !refs.every((ref, i) => ref.partName === first.partName && ref.story === first.story
          && ref.nodeId === `${tablePath}/row/${sourceRow}/cell/${i}` && ref.offsetEncoding === 'utf-16' && ref.start == null && ref.end == null)) continue
      change = { ...common, kind, rowId: row.id, sourceAuthorId: string(proof.sourceAuthorId) }
      const covered = tableRows.get(change.tableId) ?? new Set<string>()
      covered.add(change.rowId); tableRows.set(change.tableId, covered)
      rowCounts.set(change.tableId, table.rows.length)
    } else {
      if (!normalizeBlock || refs.length !== 1 || typeof revision.sourceIndex !== 'number' || !Number.isSafeInteger(revision.sourceIndex)) continue
      sourceRow = revision.sourceIndex
      const archives = list(nativeTable.deletedRows).map(record).filter(row => row.sourceIndex === sourceRow)
      const archive = archives[0], content = list(revision.content), previous = record(content[0])
      if (archives.length !== 1 || !archive || content.length !== 1 || previous.type !== 'table') continue
      const proof = record(archive.marker), rawTable = record(archive.table), at = archive.beforeIndex
      cellTexts = list(archive.cellTexts)
      if (typeof at !== 'number' || !Number.isSafeInteger(at) || at < 0 || at > table.rows.length
        || !matchesMarker(proof, revision) || previous.blockId !== `${tablePath}/removed-row/${sourceRow}`
        || rawTable.id !== previous.blockId || list(previous.rows).length !== 1 || !cellTexts.length
        || cellTexts.length !== list(record(list(previous.rows)[0]).cells).length
        || !cellTexts.every(cell => Array.isArray(cell) && cell.every(paragraph => typeof paragraph === 'string'))) continue
      try {
        const restored = normalizeDocumentTable(rawTable, `${owner.block.id}-deleted-${sourceRow}`, normalizeBlock)
        const row = restored.rows[0]
        if (!row || restored.rows.length !== 1) continue
        change = { ...common, kind, rowId: row.id, row, sourceAuthorId: string(proof.sourceAuthorId),
          beforeRowId: table.rows[at]?.id ?? null, header: (restored.headerRowCount ?? 0) === 1, rowStyle: restored.rowStyles?.[0] }
        validateDocumentArchivedTableRow(table, at, change)
      } catch (error) {
        if (!(error instanceof TypeError || error instanceof RangeError)) throw error
        continue
      }
    }
    const rowKey = JSON.stringify([change.tableId, change.rowId]), matches = pending.get(rowKey) ?? []
    matches.push(native); pending.set(rowKey, matches)
    result.set(native, { change, host: owner.host, ownerRefs: owner.ownerRefs, sourceRow, cellTexts })
  }
  for (const matches of pending.values()) if (matches.length !== 1) for (const native of matches) result.delete(native)
  for (const [native, { change }] of result) {
    // A group that refers to every live row needs whole-table ownership.
    if (change.kind === 'insertion' && tableRows.get(change.tableId)?.size === rowCounts.get(change.tableId)) result.delete(native)
  }
  return result
}

function matchesMarker(proof: Record<string, unknown>, revision: Record<string, unknown>): boolean {
  return !!string(proof.sourceId) && proof.sourceId === revision.sourceId
    && string(proof.author) === string(revision.author) && string(proof.date) === string(revision.date)
}
