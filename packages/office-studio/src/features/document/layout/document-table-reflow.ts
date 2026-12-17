import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock } from '../../../domain/model'
import { tableForBlock } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { documentTableEndMarkAnchor, documentTablePaginationContent, type DocumentTableMeasurement } from './document-table-measurement'
import { documentBlockChildContainers, isDocumentTextBlock } from '../model/document-structural-blocks'
import { documentTableCellContentContainers } from '../model/document-table-continuations'
import type { DocumentTableSourceContinuation } from './document-block-continuation'

const EPSILON = 1e-6

/** Internal source cursor, independent of the CSS height of a measured table. */
export type DocumentTableContinuation = DocumentTableSourceContinuation

/** Capture unplaced source positions instead of retaining the old column's line widths. */
export function documentTableSourceContinuation(block: DocumentBlock, measurement: DocumentTableMeasurement,
  offset: number, previous?: DocumentTableContinuation): DocumentTableContinuation | undefined {
  const table = tableForBlock(block), root = measurement.tables.find(item => item.tableId === block.id)
  if (!table || !root) throw new RangeError('表格续排缺少当前测量来源。')
  const row = root.rows.find(row => row.y + row.height > offset + EPSILON)
  if (!row || table.rows[row.row]?.id !== row.id) return undefined
  const complete = new Set(previous?.content?.complete), started = new Set(previous?.content?.started)
  const paragraphs = new Map(previous?.content?.paragraphs), tables = new Map(previous?.content?.tables)
  const noteLabelCounts = new Map(previous?.content?.noteLabelCounts)
  const before = (item: { y: number; height: number }) => item.y + item.height <= offset + EPSILON
  const visit = (blocks: readonly DocumentBlock[]): void => {
    for (const child of blocks) {
      if (complete.has(child.id)) continue
      const markerRows = ['pageBreak', 'columnBreak', 'image', 'divider'].includes(child.type)
        ? measurement.dividers.filter(item => item.blockId === child.id && item.noteBodyLabel) : []
      if (markerRows.length) {
        const consumed = markerRows.filter(before).reduce((count, item) => count + 1 + (item.noteBodyLabel?.following?.length ?? 0), 0)
        if (consumed) {
          noteLabelCounts.set(child.id, (noteLabelCounts.get(child.id) ?? 0) + consumed)
          started.add(child.id)
        }
      }
      if (child.type === DocBlockType.PageBreak) {
        if (measurement.pageBreaks?.some(boundary => boundary.blockId === child.id && boundary.at <= offset + EPSILON)
          || markerRows.length && markerRows.every(before)) complete.add(child.id)
        continue
      }
      if (child.type === DocBlockType.Table) {
        const native = measurement.tables.find(item => item.tableId === child.id)
        if (native && before(native)) { complete.add(child.id); continue }
        if (native && native.y < offset - EPSILON) {
          const cursor = documentTableSourceContinuation(child, measurement, offset, tables.get(child.id))
          if (cursor) { tables.set(child.id, cursor); started.add(child.id) }
        }
        continue
      }
      if (isDocumentTextBlock(child)) {
        const lines = measurement.lines.filter(line => (line.target.cellBlockId ?? line.target.blockId) === child.id)
        const placed = (line: DocumentTableMeasurement['lines'][number]) => {
          if (line.hiddenCellEndMark) return documentTableEndMarkAnchor(line) < offset - EPSILON
          if (line.verticalBaseline == null && !line.embedded) return before(line)
          // The physical slice uses the visible band for oversized and
          // reverse-advance lines. A clipped tail cannot start another run.
          const band = documentTablePaginationContent(line)
          return band.height > 0 && band.width > 0 ? before(band) : before(line)
        }
        const remaining = lines.filter(line => !placed(line))
        if (lines.length && !remaining.length) { complete.add(child.id); paragraphs.delete(child.id); continue }
        const consumed = lines.filter(placed)
        if (remaining.length && consumed.length) {
          const base = previous?.content?.paragraphs.get(child.id)?.lineIndex ?? 0
          paragraphs.set(child.id, { offset: Math.min(...remaining.map(line => line.start)),
            lineIndex: base + new Set(consumed.map(line => line.rowKey ?? line)).size })
          started.add(child.id)
        } else if (remaining.length && !remaining[0]!.hiddenCellEndMark && remaining[0]!.verticalBaseline == null && remaining[0]!.y >= offset - EPSILON
          && remaining[0]!.y - (remaining[0]!.paragraphBorderOpeningHeight ?? 0) <= offset + EPSILON) {
          // A cut inside top clearance has not consumed the first text line.
          // Keep only the remaining derived inset when the new column rewraps.
          const base = previous?.content?.paragraphs.get(child.id)?.lineIndex ?? 0
          paragraphs.set(child.id, { offset: Math.min(...remaining.map(line => line.start)), lineIndex: base,
            borderLeading: Math.max(0, remaining[0]!.y - offset),
            borderTop: measurement.dividers.some(divider => divider.blockId === child.id && divider.paragraphBorderSide === 'top'
              && divider.y + divider.height / 2 > offset + EPSILON) })
          started.add(child.id)
        }
      } else {
        // A clipped picture and its input line must advance together when the
        // next column uses a different width and rebuilds the remaining blocks.
        const images = measurement.images.filter(item => item.blockId === child.id).map(image => {
          const band = documentTablePaginationContent(image)
          return band.height > 0 && band.width > 0 ? band : image
        })
        const objects = [...images,
          ...measurement.dividers.filter(item => item.blockId === child.id),
          ...measurement.containers.filter(item => item.blockId === child.id)]
        if (objects.length && objects.every(before)) { complete.add(child.id); continue }
        if (objects.some(item => item.y < offset - EPSILON)) started.add(child.id)
      }
      for (const children of documentBlockChildContainers(child)) visit(children)
    }
  }
  for (const owner of documentTableGrid(table).anchors) if (owner.row <= row.row && owner.row + owner.rowSpan > row.row) {
    for (const children of documentTableCellContentContainers(owner.cell)) visit(children)
  }
  const consumedHeight = Math.max(0, offset - row.y) + (previous?.row === row.row ? previous.consumedHeight ?? 0 : 0)
  return { row: row.row, rowId: row.id, consumedHeight, content: { complete, paragraphs, started, tables, ...(noteLabelCounts.size ? { noteLabelCounts } : {}) } }
}

/** A row boundary can restart from source only after all spanning owners end. */
export function documentTableReflowRows(block: DocumentBlock): readonly number[] {
  const table = tableForBlock(block)
  if (!table) throw new RangeError('表格续排需要真实来源。')
  const grid = documentTableGrid(table), crossings = new Int32Array(table.rows.length + 1)
  for (const owner of grid.anchors) if (owner.rowSpan > 1) {
    crossings[owner.row + 1] = crossings[owner.row + 1]! + 1
    crossings[owner.row + owner.rowSpan] = crossings[owner.row + owner.rowSpan]! - 1
  }
  const rows: number[] = []
  let active = 0
  for (let row = 0; row <= table.rows.length; row++) {
    active += crossings[row]!
    if (!active) rows.push(row)
  }
  return rows
}

function lowerBoundary(rows: readonly number[], measurement: DocumentTableMeasurement, offset: number): number {
  let low = 0, high = rows.length
  while (low < high) {
    const middle = (low + high) >>> 1
    if (measurement.rowStarts[rows[middle]!]! < offset - EPSILON) low = middle + 1
    else high = middle
  }
  return low
}

export function documentTableReflowRow(rows: readonly number[], measurement: DocumentTableMeasurement, offset: number): number | undefined {
  const row = rows[lowerBoundary(rows, measurement, offset)]
  return row !== undefined && Math.abs(measurement.rowStarts[row]! - offset) <= EPSILON ? row : undefined
}

export function documentTableNextReflowOffset(rows: readonly number[], measurement: DocumentTableMeasurement, offset: number): number {
  let next = lowerBoundary(rows, measurement, offset)
  if (next < rows.length && measurement.rowStarts[rows[next]!]! <= offset + EPSILON) next++
  return next < rows.length ? measurement.rowStarts[rows[next]!]! : measurement.height
}

export function documentTableContinuationOffset(block: DocumentBlock, rows: readonly number[], measurement: DocumentTableMeasurement,
  continuation: DocumentTableContinuation): number {
  const table = tableForBlock(block)
  if (!Number.isInteger(continuation.row) || continuation.row < 0 || !table || table.rows[continuation.row]?.id !== continuation.rowId
    || !continuation.content && !rows.includes(continuation.row)) throw new RangeError('表格续排行来源不匹配或跨越合并单元格。')
  return measurement.rowStarts[continuation.row]!
}
