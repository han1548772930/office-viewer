import type { CellRange } from '../../domain/model.ts'
import type { ConditionalExpressionArea } from '../../features/conditional-formatting/conditional-format-expressions.ts'
import { SpreadsheetGeometry, type GridViewport } from './layout.ts'
import { ComputeError } from '../../compute/errors.ts'

/** Include offscreen merged owners and text-overflow owners painted by scene.ts. */
export function conditionalViewportAreas(geometry: SpreadsheetGeometry, viewport: GridViewport): ConditionalExpressionArea[] {
  const areas: ConditionalExpressionArea[] = [], owners = new Set<string>(); let count = 0
  const add = (row: number, column: number) => {
    const key = `${row}:${column}`
    if (!owners.has(key)) { owners.add(key); areas.push({ rows: [row], columns: [column] }) }
  }
  for (const pane of geometry.panes(viewport)) {
    if (pane.clip.width <= 0 || pane.clip.height <= 0) continue
    count += pane.rows.length * pane.columns.length
    if (count > 250_000) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '条件格式可见区域超过单次绘制预算。')
    areas.push({ rows: pane.rows, columns: pane.columns })
    for (const row of pane.rows) for (const column of pane.columns) {
      const merge = geometry.mergeAt(row, column)
      if (merge) add(merge.startRow, merge.startColumn)
    }
    const first = pane.columns[0], last = pane.columns.at(-1)
    if (first === undefined || last === undefined) continue
    for (const row of pane.rows) for (const column of [geometry.contentColumnBefore(row, first), geometry.contentColumnAfter(row, last)]) {
      if (column !== undefined) add(row, column)
    }
  }
  return areas
}
export function conditionalScreenshotAreas(geometry: SpreadsheetGeometry, range: CellRange): ConditionalExpressionArea[] {
  const sheet = { ...geometry.sheet, freeze: { rows: 0, columns: 0 }, outline: undefined,
    rowCount: Math.max(geometry.sheet.rowCount, range.endRow + 1), columnCount: Math.max(geometry.sheet.columnCount, range.endCol + 1) }
  const full = new SpreadsheetGeometry(sheet)
  const scrollLeft = full.columns.offset(range.startCol), scrollTop = full.rows.offset(range.startRow)
  return conditionalViewportAreas(full, { zoom: 1, scrollLeft, scrollTop,
    width: full.columns.offset(range.endCol + 1) - scrollLeft + full.headerWidth,
    height: full.rows.offset(range.endRow + 1) - scrollTop + full.headerHeight })
}
