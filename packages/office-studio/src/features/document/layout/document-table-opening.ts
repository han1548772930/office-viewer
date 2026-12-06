import type { DocumentBlock } from '../../../domain/model'
import { tableForBlock } from '../model/document-model'
import { documentTableSoftKeep, type DocumentTableMeasurement } from './document-table-measurement'

/** A preceding kept paragraph owns the table's first visible fragment. Whole
 * nonsplitting rows are reserved only when a fresh page can contain them. */
export function documentTableOpeningHeight(block: DocumentBlock, measurement: DocumentTableMeasurement, fullRoom: number, includeSpacing = true): number {
  const firstRow = measurement.rowHeights[0] ?? 0
  if (firstRow <= 0) return 0
  const items = measurement.indivisible.filter(item => !documentTableSoftKeep(item) && item.start < firstRow - 1e-6 && item.end > 0)
  let firstVisible = items.length ? Number.POSITIVE_INFINITY : Math.min(firstRow, fullRoom)
  for (const item of items) firstVisible = Math.min(firstVisible, item.end)
  // Parallel cells can have different first-line heights. The table cutter
  // cannot expose an opening that crosses another first visible line.
  for (const item of items) if (item.start < firstVisible - 1e-6) firstVisible = Math.max(firstVisible, item.end)
  const unsplit = measurement.indivisible.filter(item => documentTableSoftKeep(item) && item.start <= 1e-6
    && item.end > 0 && item.end <= fullRoom + 1e-6)
  let opening = firstVisible
  for (const item of unsplit) opening = Math.max(opening, item.end)
  const style = tableForBlock(block)?.style
  const legacyOffset = style?.positioning ? 0 : Math.max(0, style?.offsetY ?? 0)
  return opening + (includeSpacing ? block.style.spaceBefore + legacyOffset : 0)
}
