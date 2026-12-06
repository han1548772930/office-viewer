import type { DocumentModel } from '../../../domain/model'
import { documentTableFormatRevisionOwner, restoreDocumentTableFormat, type DocumentTableFormatRevision } from '../model/document-table-format-revisions'
import type { DocumentSelection } from '../model/document-model'
import { createDocumentTableViewSelection } from '../model/document-table-selection'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from './document-block-host'

export function documentTableFormatReviewLocation(model: DocumentModel, change: DocumentTableFormatRevision) {
  const owner = documentTableFormatRevisionOwner(model, change)
  if (!owner) throw new RangeError('表格属性修订的宿主已失效。')
  const { host, range } = owner
  const scoped = host ? documentModelForStoredBlockHost(model, host) : model
  const kind = change.scope === 'row' || change.scope === 'cell' ? change.scope : 'table'
  const selection = createDocumentTableViewSelection(scoped, change.tableId, range, kind)
  return { ...owner, scoped, selection }
}

export function documentTableFormatMatchesSelection(model: DocumentModel, change: DocumentTableFormatRevision, selection: DocumentSelection): boolean {
  const owner = documentTableFormatRevisionOwner(model, change)
  if (!owner) return false
  const selected = selection.tableSelection
  if (selected) {
    const { range } = owner, target = selected.range
    return selected.tableId === change.tableId && target.startRow <= range.endRow && target.endRow >= range.startRow
      && target.startColumn <= range.endColumn && target.endColumn >= range.startColumn
  }
  return [selection.anchor, selection.focus].some(point => {
    if (point.blockId !== change.tableId || point.row === undefined || point.col === undefined) return false
    const cell = owner.grid.storedCell(point.row, point.col), range = owner.range
    return !!cell && cell.row <= range.endRow && cell.row + cell.rowSpan - 1 >= range.startRow
      && cell.column <= range.endColumn && cell.column + cell.colSpan - 1 >= range.startColumn
  })
}

export function restoreDocumentTableFormats(model: DocumentModel, changes: readonly DocumentTableFormatRevision[]): void {
  for (const change of changes) {
    const owner = documentTableFormatReviewLocation(model, change)
    restoreDocumentTableFormat(owner, change)
    if (owner.host) applyDocumentBlockHostModel(model, owner.host, owner.scoped, { stored: true })
  }
}
