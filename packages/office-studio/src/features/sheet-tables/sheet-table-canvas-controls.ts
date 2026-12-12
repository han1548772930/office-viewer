import type { SheetTableModel } from '../../domain/model.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import { intersectRect } from '../../rendering/geometry.ts'
import { sheetTableThemeByName } from './sheet-table-style.ts'
import { sheetTableDataRows } from './sheet-table-filter.ts'

export type SheetTableCanvasAction = 'rename' | 'range' | 'theme' | 'settings' | 'delete'
export const sheetTableCanvasMenu = [
  { key: 'rename', label: '重命名表格' }, { key: 'range', label: '更新表格范围' },
  { key: 'theme', label: '设置表格主题' }, { key: 'settings', label: '表格设置' },
  { key: 'delete', label: '删除表格', danger: true },
] satisfies Array<{ key: SheetTableCanvasAction; label: string; danger?: boolean }>

function colors(table: SheetTableModel, geometry: SpreadsheetGeometry) {
  const theme = table.styleDefinition ?? (table.nativeStyleSource ? undefined : sheetTableThemeByName(table.styleName, geometry.sheet))
  return { fill: theme?.headerRowStyle?.fill ?? '#355bb7', text: theme?.headerRowStyle?.font?.color ?? '#fff' }
}

export function sheetTableAnchors(geometry: SpreadsheetGeometry, viewport: GridViewport, tables: readonly SheetTableModel[]) {
  const panes = geometry.panes(viewport), zoom = viewport.zoom
  return tables.flatMap(table => {
    const { startRow, startCol } = table.range
    const pane = panes.find(part => part.rows.includes(startRow) && part.columns.includes(startCol))
    if (!pane) return []
    const cell = geometry.cellRect(startRow, startCol, viewport, false)
    const width = Math.max(122, Math.min(240, table.name.length * 8.5 + 54)), height = 28
    const rect = { x: cell.x, y: cell.y - height * zoom, width: width * zoom, height: height * zoom }
    const clip = intersectRect(rect, pane.clip)
    if (clip.width <= 0 || clip.height <= 0 || cell.width <= 0 || cell.height <= 0) return []
    const inset = [clip.y - rect.y, rect.x + rect.width - clip.x - clip.width, rect.y + rect.height - clip.y - clip.height, clip.x - rect.x]
    return [{ table, ...colors(table, geometry), left: rect.x, top: rect.y, width,
      clipPath: `inset(${inset.map(value => `${Math.max(0, value / zoom)}px`).join(' ')})` }]
  })
}

export function sheetTableInsertHandle(geometry: SpreadsheetGeometry, viewport: GridViewport, tables: readonly SheetTableModel[], x: number, y: number) {
  const hit = geometry.hitTest(x, y, viewport)
  if (hit?.kind !== 'cell') return
  const table = tables.find(({ range }) => hit.row >= range.startRow && hit.row <= range.endRow && hit.column >= range.startCol && hit.column <= range.endCol)
  if (!table || table.range.endRow >= 1_048_575) return
  const rows = sheetTableDataRows(table)
  if (hit.row < rows.startRow || hit.row > rows.endRow) return
  const cell = geometry.cellRect(hit.row, table.range.startCol, viewport, false)
  const size = 22 * viewport.zoom, half = size / 2
  const pane = geometry.panes(viewport).find(part => part.rows.includes(hit.row) && part.columns.includes(table.range.startCol))
  if (!pane || cell.width <= 0 || cell.height <= 0) return
  const left = Math.min(cell.x, Math.max(pane.clip.x, cell.x - half)), top = cell.y + cell.height - half
  const visible = intersectRect({ x: left, y: top, width: size, height: size }, pane.clip)
  if (visible.width <= 0 || visible.height <= 0) return
  const inset = [visible.y - top, left + size - visible.x - visible.width, top + size - visible.y - visible.height, visible.x - left]
  return { tableId: table.id, index: hit.row + 1, left, top, size, fill: colors(table, geometry).fill,
    clipPath: `inset(${inset.map(value => `${Math.max(0, value)}px`).join(' ')})` }

}
