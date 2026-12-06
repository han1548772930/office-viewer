import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { documentEditingBlockHost, documentStoredBlockHosts } from './document-block-host'
import { findDocumentBlock, tableForBlock, type DocumentTable, type DocumentTableRow } from './document-model'
import { supportedRevisionParagraph } from './document-paragraph-revisions'
import { documentBlockChildContainers } from './document-structural-blocks'
import { documentTableGrid } from './document-table-grid'
import { documentTableCellBlocks } from './document-table-continuations'

interface DocumentTableRowRevisionAuthor {
  id: string
  tableId: string
  rowId: string
  author: string
  authorId?: string
  sourceAuthorId?: string
  date?: string
}

export type DocumentTableRowRevision = DocumentTableRowRevisionAuthor & (
  | { kind: 'insertion' }
  | { kind: 'deletion'; row: DocumentTableRow; beforeRowId: string | null; header: boolean; rowStyle?: Record<string, unknown> }
)
export type DocumentDeletedTableRowRevision = Extract<DocumentTableRowRevision, { kind: 'deletion' }>

export function documentTableRowRevisionOwner(model: DocumentModel, change: DocumentTableRowRevision) {
  const owners = [{ host: documentEditingBlockHost(model), blocks: model.blocks }, ...documentStoredBlockHosts(model)]
  for (const { host, blocks } of owners) {
    const block = findDocumentBlock({ blocks }, change.tableId), table = block && tableForBlock(block)
    if (!block || !table) continue
    const anchor = change.kind === 'deletion' ? change.beforeRowId : change.rowId
    const row = anchor === null ? table.rows.length : table.rows.findIndex(row => row.id === anchor)
    if (row >= 0) return { block, table, row, host }
  }
}

export function documentArchivedTableRowBlocks(change: DocumentDeletedTableRowRevision): DocumentBlock[] {
  return change.row.cells.flatMap(cell => documentTableCellBlocks(cell))
}

/** A deleted row contributes no active cells until restored in its retained slot. */
export function validateDocumentArchivedTableRow(table: DocumentTable, at: number, change: DocumentDeletedTableRowRevision): void {
  if (change.rowId !== change.row.id || table.rows.some(row => row.id === change.rowId)
    || !change.row.cells.length || change.row.cells.some(cell => cell.rowSpan !== 1)
    || !documentArchivedTableRowBlocks(change).every(supportedRevisionParagraph)) {
    throw new RangeError('归档表格行的内容或标识无效。')
  }
  const grid = documentTableGrid(table), rowGrid = documentTableGrid({ rows: [change.row] })
  const headers = table.headerRowCount ?? 0
  if (!Number.isSafeInteger(at) || at < 0 || at > table.rows.length || rowGrid.columnCount !== grid.columnCount
    || grid.anchors.some(owner => owner.row < at && at < owner.row + owner.rowSpan)
    || (change.header ? at > headers : at < headers)) throw new RangeError('归档表格行与当前位置的网格或表头冲突。')
  const cells = new Set(grid.anchors.map(owner => owner.cell.id))
  if (change.row.cells.some(cell => cells.has(cell.id))) throw new RangeError('归档单元格标识被其他行使用。')
}

export function restoreDocumentArchivedTableRow(table: DocumentTable, at: number, change: DocumentDeletedTableRowRevision): void {
  validateDocumentArchivedTableRow(table, at, change)
  if (change.header) table.headerRowCount = (table.headerRowCount ?? 0) + 1
  if (at === 0) table.titleRow = false
  if (table.rowStyles || change.rowStyle) {
    table.rowStyles = Array.from({ length: table.rows.length }, (_row, index) => table.rowStyles?.[index] ?? {})
    table.rowStyles.splice(at, 0, change.rowStyle ?? {})
  }
  table.rows.splice(at, 0, change.row)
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
