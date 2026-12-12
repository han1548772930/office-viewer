import type { GridViewport, SpreadsheetGeometry } from './layout.ts'
import type { RectCommand } from '../contracts.ts'
import { sheetSelectionOutlineCommand } from './selection.ts'

export function threadPanelMarkCommands(geometry: SpreadsheetGeometry, viewport: GridViewport,
  mark: { row: number; column: number }): RectCommand[] {
  const { row, column } = mark
  if (row < 0 || column < 0 || row >= geometry.rows.count || column >= geometry.columns.count || geometry.page) return []
  const range = geometry.expandMergedRange({ startRow: row, endRow: row, startColumn: column, endColumn: column })
  return geometry.panes(viewport).flatMap(pane => {
    const rect = sheetSelectionOutlineCommand(geometry, range, viewport, pane, '#FFBD37', 1)
    return rect ? [{ ...rect, fill: 'rgba(255, 189, 55, 0.35)' }] : []
  })
}
