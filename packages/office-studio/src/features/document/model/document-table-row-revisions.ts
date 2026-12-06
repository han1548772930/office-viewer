import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { documentEditingBlockHost, documentStoredBlockHosts } from './document-block-host'
import { findDocumentBlock, tableForBlock } from './document-model'
import { supportedRevisionParagraph } from './document-paragraph-revisions'
import { documentBlockChildContainers } from './document-structural-blocks'
import { documentTableGrid } from './document-table-grid'
import { documentTableCellBlocks } from './document-table-continuations'

export interface DocumentTableRowRevision {
  id: string
  kind: 'insertion'
  tableId: string
  rowId: string
  author: string
  authorId?: string
  sourceAuthorId?: string
  date?: string
}

export function documentTableRowRevisionOwner(model: DocumentModel, change: DocumentTableRowRevision) {
  const owners = [{ host: documentEditingBlockHost(model), blocks: model.blocks }, ...documentStoredBlockHosts(model)]
  for (const { host, blocks } of owners) {
    const block = findDocumentBlock({ blocks }, change.tableId), table = block && tableForBlock(block)
    if (!block || !table) continue
    const row = table.rows.findIndex(row => row.id === change.rowId)
    if (row >= 0) return { block, table, row, host }
  }
}

export function documentTableRowRevisionBlocks(block: DocumentBlock, row: number): DocumentBlock[] {
  return tableForBlock(block)?.rows[row]?.cells.flatMap(cell => documentTableCellBlocks(cell)) ?? []
}

/** Removing this row must leave the remaining vertical merge ownership intact. */
export function supportsDocumentTableRowRevision(block: DocumentBlock, row: number): boolean {
  const table = tableForBlock(block), cells = table?.rows[row]?.cells
  if (!table || !cells?.length || table.rows.length <= 1) return false
  if (documentTableGrid(table).anchors.some(owner => owner.row <= row && row < owner.row + owner.rowSpan && owner.rowSpan > 1)) return false
  const content = documentTableRowRevisionBlocks(block, row)
  return content.length > 0 && content.every(supportedRevisionParagraph)
}

export function* documentRevisionTableBlocks(blocks: readonly DocumentBlock[]): Generator<DocumentBlock> {
  for (const block of blocks) {
    if (block.type === 'table') yield block
    for (const children of documentBlockChildContainers(block)) yield* documentRevisionTableBlocks(children)
  }
}
