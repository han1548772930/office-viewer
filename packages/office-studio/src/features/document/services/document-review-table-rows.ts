import { DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { executeDocumentTableCommand } from '../commands/table-commands'
import { findDocumentBlock, runText } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { createDocumentTableViewSelection } from '../model/document-table-selection'
import { assertArchivedRowPictureOwners, documentArchivedTableParagraphs, documentArchivedTableRowBlocks, documentTableRowRevisionBlocks, documentTableRowRevisionOwner, restoreDocumentArchivedTableRow,
  supportsDocumentTableRowInsertionRevision, validateDocumentArchivedTableRow,
  type DocumentTableRowRevision } from '../model/document-table-row-revisions'
import { assertDocumentPermission, permissionTargetsForTableRowRevision, type DocumentPermissionContext } from '../permissions/document-permissions'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from './document-block-host'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'

export function documentTableRowReviewLocation(model: DocumentModel, change: DocumentTableRowRevision) {
  const owner = documentTableRowRevisionOwner(model, change)
  if (!owner) throw new RangeError('表格行修订的宿主已失效。')
  const { host, table, row, block } = owner
  const scoped = host ? documentModelForStoredBlockHost(model, host) : model
  const grid = documentTableGrid(table)
  const location = Math.min(row, table.rows.length - 1)
  const selection = createDocumentTableViewSelection(scoped, change.tableId,
    { startRow: location, endRow: location, startColumn: 0, endColumn: grid.columnCount - 1 }, 'row')
  const blocks = documentArchivedTableParagraphs(change.kind === DocRevisionKind.Deletion
    ? documentArchivedTableRowBlocks(change) : documentTableRowRevisionBlocks(block, row))
  return { ...owner, scoped, selection, blocks }
}

export function assertDocumentTableRowReviewAllowed(model: DocumentModel, change: DocumentTableRowRevision,
  permission: DocumentPermissionContext, decision: 'accept' | 'reject'): void {
  const targets = permissionTargetsForTableRowRevision(model, change)
  assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets)
  assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
  if (decision === 'reject') {
    const location = documentTableRowReviewLocation(model, change)
    if (change.kind === DocRevisionKind.Deletion) validateDocumentArchivedTableRow(location.table, location.row, change)
    else if (!supportsDocumentTableRowInsertionRevision(location.block, location.row)) throw new RangeError('此修订行缺少可完整处理的内容。')
    assertDocumentTextSelectionEditable(location.scoped, location.selection)
  }
}

export function rejectDocumentTableRowRevisions(model: DocumentModel, rows: readonly DocumentTableRowRevision[],
  ids: ReadonlySet<string>, permission: DocumentPermissionContext) {
  assertArchivedRowPictureOwners(model, rows)
  let pending = [...rows]
  const removedBlockIds: string[] = []
  // First make archived rows live. Re-anchor earlier archives sharing the
  // boundary before the restored row to retain their original order.
  for (const original of rows) {
    if (original.kind !== DocRevisionKind.Deletion || !ids.has(original.id)) continue
    const index = pending.findIndex(change => change.id === original.id)
    const change = pending[index]!
    if (change.kind !== DocRevisionKind.Deletion) throw new RangeError('归档表格行类型已改变。')
    const { scoped, table, row, host, block } = documentTableRowReviewLocation(model, change)
    restoreDocumentArchivedTableRow(table, row, change)
    delete block.metadata.html
    if (host) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
    pending = pending.flatMap((other, current) => {
      if (current === index) return []
      return [current < index && other.kind === DocRevisionKind.Deletion && other.tableId === change.tableId && other.beforeRowId === change.beforeRowId
        ? { ...other, beforeRowId: change.rowId } : other]
    })
  }
  for (const change of rows) {
    if (change.kind !== DocRevisionKind.Insertion || !ids.has(change.id)) continue
    const { scoped, selection, blocks, host, block, table, row } = documentTableRowReviewLocation(model, change)
    if (!supportsDocumentTableRowInsertionRevision(block, row)) throw new RangeError('表格行修订缺少可保留的相邻网格。')
    const nextId = table.rows[row + 1]?.id ?? null
    const grid = documentTableGrid(table)
    executeDocumentTableCommand(scoped, selection, { id: 'doc.command.table-delete-rows', tableId: change.tableId,
      range: { startRow: row, endRow: row, startColumn: 0, endColumn: grid.columnCount - 1 } }, permission)
    if (host) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
    for (const block of blocks) if (!findDocumentBlock(scoped, block.id)) removedBlockIds.push(block.id)
    pending = pending.filter(other => other.id !== change.id).map(other =>
      other.kind === DocRevisionKind.Deletion && other.tableId === change.tableId && other.beforeRowId === change.rowId
        ? { ...other, beforeRowId: nextId } : other)
  }
  return { pending, removedBlockIds }
}

export function markDocumentTableRowRevisions(model: DocumentModel, rows: readonly DocumentTableRowRevision[]): void {
  // The markup projection materializes removed rows, while insertion markup
  // remains independent and keeps its live row geometry.
  for (const change of rows) {
    if (change.kind === DocRevisionKind.Deletion) {
      const { scoped, table, row, host, blocks } = documentTableRowReviewLocation(model, change)
      restoreDocumentArchivedTableRow(table, row, change)
      for (const { id } of blocks) {
        const block = findDocumentBlock(scoped, id)
        if (block) block.runs = block.runs.map(run => ({ ...run, strike: true }))
      }
      if (host) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
      continue
    }
    const { scoped, blocks, host } = documentTableRowReviewLocation(model, change)
    for (const block of blocks) if (runText(block.runs)) block.runs = block.runs.map(run => ({ ...run, underline: true }))
    if (host) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
  }
}
