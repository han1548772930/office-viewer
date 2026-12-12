import { createParagraph, documentId, type DocumentCell } from './document-model'
import type { DocumentTableCellRange, DocumentTableGrid, DocumentTableGridCell } from './document-table-grid'

/** The compact grid removes covered cells. Keep only identities, in row-major order. */
export function documentTableMergeOrigin(grid: DocumentTableGrid, range: DocumentTableCellRange,
  owners: readonly DocumentTableGridCell[]): NonNullable<DocumentCell['mergeOrigin']> {
  return { version: 1, columns: range.endColumn - range.startColumn + 1,
    rows: grid.table.rows.slice(range.startRow, range.endRow + 1).map(row => row.id),
    cells: owners.map(({ cell }) => ({ id: cell.id, blockIds: cell.blocks.map(block => block.id) })) }
}

/** Split live paragraphs only when every identity still matches. A reordered or
 * replaced document keeps all current blocks on its owner, with no stale replay. */
export function documentTableSplitContents(grid: DocumentTableGrid, owner: DocumentTableGridCell, occupied?: ReadonlySet<string>) {
  const { cell, row, rowSpan, colSpan } = owner, origin = cell.mergeOrigin
  if (origin?.version !== 1 || origin.columns !== colSpan || !Array.isArray(origin.rows) || origin.rows.length !== rowSpan
    || !Array.isArray(origin.cells) || origin.cells.length !== rowSpan * colSpan || origin.cells[0]?.id !== cell.id
    || cell.style.nativeContinuationContent || cell.style.nativeContinuations) return
  for (let index = 0; index < rowSpan; index++) {
    if (origin.rows[index] !== grid.table.rows[row + index]?.id) return
  }
  const live = occupied ?? new Set(grid.anchors.map(item => item.cell.id))
  const reserved = new Set<string>()
  const contents: Array<Pick<DocumentCell, 'id' | 'blocks'>> = []
  let cursor = 0
  for (const part of origin.cells) {
    if (!part || typeof part.id !== 'string' || !part.id || reserved.has(part.id)
      || part.id !== cell.id && live.has(part.id) || !Array.isArray(part.blockIds)
      || cursor + part.blockIds.length > cell.blocks.length) return
    reserved.add(part.id)
    const start = cursor
    for (const id of part.blockIds) {
      if (typeof id !== 'string' || !id || id !== cell.blocks[cursor++]?.id) return
    }
    contents.push({ id: part.id, blocks: cell.blocks.slice(start, cursor) })
  }
  return cursor === cell.blocks.length ? contents : undefined
}

export function documentTableMergeSlotRemoved(owner: DocumentTableGridCell, index: number,
  axis: 'row' | 'column', start: number, end: number): boolean {
  const slot = axis === 'row' ? owner.row + Math.floor(index / owner.colSpan) : owner.column + index % owner.colSpan
  return slot >= start && slot <= end
}

/** A local merge has one live block array, but its surviving slots must keep
 * their own contents when an axis is removed. Native continuations have their
 * own row deletion rules and never enter this path. */
export function documentTableTrimMerge(grid: DocumentTableGrid, owner: DocumentTableGridCell, axis: 'row' | 'column',
  start: number, end: number, occupied: Set<string>): boolean {
  const { cell, colSpan } = owner, origin = cell.mergeOrigin
  if (!origin || cell.style.nativeContinuationContent || cell.style.nativeContinuations) return false
  const contents = documentTableSplitContents(grid, owner, occupied)
  if (!contents) {
    // Once paragraph boundaries change there is no safe partition. Preserve
    // the current paragraphs on the surviving owner.
    delete cell.mergeOrigin
    return true
  }
  const keep = (index: number) => !documentTableMergeSlotRemoved(owner, index, axis, start, end)
  const cells = origin.cells.filter((_, index) => keep(index))
  const first = cells[0]
  if (!first) return false
  const rows = origin.rows.filter((_, index) => axis !== 'row' || keep(index * colSpan))
  cell.id = first.id
  occupied.add(first.id)
  cell.blocks = contents.flatMap((part, index) => keep(index) ? part.blocks : [])
  if (cells.length === 1) {
    if (first.inserted && !cell.blocks.length) cell.blocks = [createParagraph()]
    delete cell.mergeOrigin
  } else cell.mergeOrigin = { version: 1, rows, columns: cells.length / rows.length, cells }
  return true
}

/** Inserting inside a local merge creates covered slots with no visible text.
 * Their blank paragraphs are materialized only when the cells become independent. */
export function documentTableExtendMerge(cell: DocumentCell, axis: 'row' | 'column', offset: number,
  amount: number, insertedRows?: readonly string[]): void {
  const origin = cell.mergeOrigin
  if (!origin || origin.version !== 1 || origin.columns !== cell.colSpan || !Array.isArray(origin.rows)
    || origin.rows.length !== cell.rowSpan || !Array.isArray(origin.cells) || origin.cells.length !== cell.colSpan * cell.rowSpan
    || offset < 1 || offset >= (axis === 'row' ? cell.rowSpan : cell.colSpan)) return
  const rows = origin.rows.slice()
  if (axis === 'row') {
    if (insertedRows?.length !== amount) return
    rows.splice(offset, 0, ...insertedRows)
  }
  const columns = origin.columns + (axis === 'column' ? amount : 0)
  const cells: typeof origin.cells = []
  let cursor = 0
  for (let row = 0; row < rows.length; row++) for (let column = 0; column < columns; column++) {
    const slot = axis === 'row' ? row : column
    cells.push(slot >= offset && slot < offset + amount
      ? { id: documentId('cell'), blockIds: [], inserted: true } : origin.cells[cursor++]!)
  }
  cell.mergeOrigin = { version: 1, rows, columns, cells }
}
