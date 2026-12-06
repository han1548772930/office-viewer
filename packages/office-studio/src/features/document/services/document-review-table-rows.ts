import type { DocumentModel } from '../../../domain/model'
import { executeDocumentTableCommand } from '../commands/table-commands'
import { runText } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { createDocumentTableViewSelection } from '../model/document-table-selection'
import { documentTableRowRevisionBlocks, documentTableRowRevisionOwner, supportsDocumentTableRowRevision,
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
  const selection = createDocumentTableViewSelection(scoped, change.tableId,
    { startRow: row, endRow: row, startColumn: 0, endColumn: grid.columnCount - 1 }, 'row')
  const blocks = documentTableRowRevisionBlocks(block, row)
  return { ...owner, scoped, selection, blocks }
}

export function assertDocumentTableRowReviewAllowed(model: DocumentModel, change: DocumentTableRowRevision,
  permission: DocumentPermissionContext, decision: 'accept' | 'reject'): void {
  const targets = permissionTargetsForTableRowRevision(model, change)
  assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets)
  assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', targets)
  if (decision === 'reject') {
    const location = documentTableRowReviewLocation(model, change)
    if (!supportsDocumentTableRowRevision(location.block, location.row)) throw new RangeError('此修订行含有当前无法完整移除的内容或跨行合并。')
    assertDocumentTextSelectionEditable(location.scoped, location.selection)
  }
}

export function rejectDocumentTableRowRevision(model: DocumentModel, change: DocumentTableRowRevision, permission: DocumentPermissionContext): string[] {
  const { scoped, selection, blocks, host, block, row } = documentTableRowReviewLocation(model, change)
  if (!supportsDocumentTableRowRevision(block, row)) throw new RangeError('表格行修订缺少可保留的相邻网格。')
  executeDocumentTableCommand(scoped, selection, { id: 'doc.command.table-delete-rows' }, permission)
  if (host) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
  return blocks.map(block => block.id)
}

export function markDocumentTableRowRevision(model: DocumentModel, change: DocumentTableRowRevision): void {
  const { scoped, blocks, host } = documentTableRowReviewLocation(model, change)
  for (const block of blocks) if (runText(block.runs)) block.runs = block.runs.map(run => ({ ...run, underline: true }))
  if (host) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
}
