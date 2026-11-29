import type { DocumentBlock } from '../../../domain/model'
import { tableForBlock } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import type { DocumentTableMeasurement } from './document-table-measurement'

const EPSILON = 1e-6

/** Internal source cursor, independent of the CSS height of a measured table. */
export interface DocumentTableContinuation { row: number; rowId: string }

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
    || !rows.includes(continuation.row)) throw new RangeError('表格续排行来源不匹配或跨越合并单元格。')
  return measurement.rowStarts[continuation.row]!
}
