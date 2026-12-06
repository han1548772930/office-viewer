import type { DocumentModel } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { sameDocumentBlockHost } from './document-block-host'
import { documentBookmarkMetadata } from './document-bookmark-anchors'
import { documentId } from './document-model'
import { documentTableRowRevisionBlocks, documentTableRowRevisionOwner, supportsDocumentTableRowRevision,
  validateDocumentArchivedTableRow, type DocumentDeletedTableRowRevision, type DocumentTableRowRevision } from './document-table-row-revisions'
import type { DocumentRevisionActor, DocumentRevisionState } from './document-revisions'

export interface DocumentTableRowEdit { kind: 'insertion' | 'deletion'; tableId: string; rowIds: string[] }

/** An ordinary row command supplies the exact stable IDs it changed. Resolve
 * them against both snapshots before attributing a structural change. */
export function reconcileTrackedDocumentTableRows(before: DocumentModel, after: DocumentModel, state: DocumentRevisionState,
  edits: readonly DocumentTableRowEdit[], actor: DocumentRevisionActor, date: string): DocumentTableRowRevision[] {
  let rows = [...state.tableRows ?? []]
  for (const edit of edits) {
    const candidates = edit.rowIds.map(rowId => ({ tableId: edit.tableId, rowId, kind: 'insertion' as const,
      id: documentId('revision'), author: actor.author || actor.userId, authorId: actor.userId, date }))
    if (edit.kind === 'insertion') {
      for (const change of candidates) {
        const owner = documentTableRowRevisionOwner(after, change)
        if (owner && (!owner.host || owner.host.kind === 'story') && !documentTableRowRevisionOwner(before, change)
          && supportsDocumentTableRowRevision(owner.block, owner.row)
          && !rows.some(row => row.tableId === change.tableId && row.rowId === change.rowId)) rows.push(change)
      }
      continue
    }
    const sample = candidates[0], removed = new Set(edit.rowIds)
    const original = sample && documentTableRowRevisionOwner(before, sample)
    const liveAnchor = original?.table.rows.find(row => !removed.has(row.id))
    const current = liveAnchor && documentTableRowRevisionOwner(after, { ...sample!, rowId: liveAnchor.id })
    if (!original || !current || original.host && original.host.kind !== 'story' || !sameDocumentBlockHost(original.host, current.host)
      || !equivalentModelData(original.table.rows.filter(row => !removed.has(row.id)).map(row => row.id), current.table.rows.map(row => row.id))) continue
    const archives: DocumentDeletedTableRowRevision[] = []
    const retained = new Set(current.table.rows.map(row => row.id))
    const successor = new Map<string, string | null>()
    let next: string | null = null
    for (const row of [...original.table.rows].reverse()) {
      if (retained.has(row.id)) next = row.id
      else successor.set(row.id, next)
    }
    let supported = true
    for (const change of candidates) {
      const index = original.table.rows.findIndex(row => row.id === change.rowId)
      const xmlRow = original.table.rows[index]
      const existing = rows.find(row => row.kind === 'insertion' && row.tableId === edit.tableId && row.rowId === change.rowId)
      if (!xmlRow || !supportsDocumentTableRowRevision(original.block, index) || existing && existing.authorId !== actor.userId
        || hasOwnedDependencies(before, state, edit.tableId, change.rowId, documentTableRowRevisionBlocks(original.block, index).map(block => block.id))) {
        supported = false; break
      }
      if (existing) continue
      const beforeRowId = successor.get(change.rowId) ?? null
      const archive: DocumentDeletedTableRowRevision = { ...change, kind: 'deletion', row: xmlRow, beforeRowId,
        header: index < (original.table.headerRowCount ?? 0), rowStyle: original.table.rowStyles?.[index] }
      try {
        const at = beforeRowId === null ? current.table.rows.length : current.table.rows.findIndex(row => row.id === beforeRowId)
        validateDocumentArchivedTableRow(current.table, at, archive)
      } catch (error) {
        if (!(error instanceof TypeError || error instanceof RangeError)) throw error
        supported = false; break
      }
      archives.push(archive)
    }
    if (!supported) continue
    const authored = new Map(archives.map(archive => [archive.rowId, archive]))
    const beforeAnchor = new Map<string | null, DocumentDeletedTableRowRevision[]>()
    const retainedRows: DocumentTableRowRevision[] = []
    for (const change of rows) {
      if (change.tableId !== edit.tableId) { retainedRows.push(change); continue }
      if (change.kind === 'insertion') {
        if (!removed.has(change.rowId)) retainedRows.push(change)
        continue
      }
      const previous = beforeAnchor.get(change.beforeRowId) ?? []
      previous.push(change); beforeAnchor.set(change.beforeRowId, previous)
    }
    for (const row of original.table.rows) {
      for (const archive of beforeAnchor.get(row.id) ?? []) {
        retainedRows.push(removed.has(row.id) ? { ...archive, beforeRowId: successor.get(row.id) ?? null } : archive)
      }
      const created = authored.get(row.id)
      if (created) retainedRows.push(created)
    }
    retainedRows.push(...beforeAnchor.get(null) ?? [])
    rows = retainedRows
  }
  return rows
}

function hasOwnedDependencies(model: DocumentModel, state: DocumentRevisionState, tableId: string, rowId: string, ids: readonly string[]): boolean {
  const owned = new Set(ids)
  return state.changes.some(change => owned.has(change.blockId))
    || state.paragraphFormats?.some(change => owned.has(change.blockId)) === true
    || state.unresolved.some(change => change.blockIds.includes(tableId) || change.blockIds.some(id => owned.has(id)))
    || model.contentControls?.some(control => owned.has(control.blockId) || control.blockRange?.blockIds.some(id => owned.has(id))
      || control.tableRowRange?.tableId === tableId && control.tableRowRange.rowIds.includes(rowId)) === true
    || documentBookmarkMetadata(model.metadata).some(bookmark => owned.has(bookmark.start.blockId) || owned.has(bookmark.end.blockId))
    || Object.values(model.comments ?? {}).some(comment => comment.anchor.some(anchor => owned.has(anchor.blockId)))
}
