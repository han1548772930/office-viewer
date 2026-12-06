import type { DocumentModel } from '../../../domain/model'
import { documentTableFormatRevisionOwner, applyDocumentTableFormat, type DocumentTableFormatRevision } from '../model/document-table-format-revisions'
import { documentTableGrid, documentTableWholeRange } from '../model/document-table-grid'
import { createDocumentTableViewSelection } from '../model/document-table-selection'
import { applyDocumentBlockHostModel, documentModelForStoredBlockHost } from './document-block-host'

export function documentTableFormatReviewLocation(model: DocumentModel, change: DocumentTableFormatRevision) {
  const owner = documentTableFormatRevisionOwner(model, change.tableId)
  if (!owner) throw new RangeError('表格属性修订的宿主已失效。')
  const { host, table } = owner
  const scoped = host ? documentModelForStoredBlockHost(model, host) : model
  const selection = createDocumentTableViewSelection(scoped, change.tableId, documentTableWholeRange(documentTableGrid(table)), 'table')
  return { ...owner, scoped, selection }
}

export function restoreDocumentTableFormats(model: DocumentModel, changes: readonly DocumentTableFormatRevision[]): void {
  for (const change of changes) {
    const { scoped, table, block, host } = documentTableFormatReviewLocation(model, change)
    table.style = applyDocumentTableFormat(table.style, change.before)
    delete block.metadata.html
    if (host) applyDocumentBlockHostModel(model, host, scoped, { stored: true })
  }
}
