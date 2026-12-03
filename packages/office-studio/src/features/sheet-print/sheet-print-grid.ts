import type { DrawCommand, RenderRect } from '../../rendering/contracts.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import { intersectRect } from '../../rendering/geometry.ts'
import type { SheetPrintPage } from './sheet-print-layout.ts'
/** Page boundaries project through the same frozen panes as cell painting.
 * Only visible dash segments are generated, even for a whole-sheet print area. */
export function sheetPrintGridCommands(geometry: SpreadsheetGeometry, viewport: GridViewport, pages: readonly SheetPrintPage[], color: string): DrawCommand[] {
  const result: DrawCommand[] = [], z = viewport.zoom
  const dashed = (x1: number, y1: number, x2: number, y2: number, clip: RenderRect) => {
    const horizontal = y1 === y2, start = horizontal ? Math.max(x1, clip.x) : Math.max(y1, clip.y), end = horizontal ? Math.min(x2, clip.x + clip.width) : Math.min(y2, clip.y + clip.height)
    if (horizontal ? y1 < clip.y || y1 > clip.y + clip.height : x1 < clip.x || x1 > clip.x + clip.width) return
    const origin = horizontal ? x1 : y1, period = 10, dash = 6
    for (let point = origin + Math.floor((start - origin) / period) * period; point < end; point += period) {
      const from = Math.max(start, point), to = Math.min(end, point + dash)
      if (to > from) result.push({ kind: 'line', x1: horizontal ? from : x1, y1: horizontal ? y1 : from,
        x2: horizontal ? to : x2, y2: horizontal ? y2 : to, color, width: 1, pixelSnap: true, clip })
    }
  }
  for (const page of pages) {
    if (page.sheetId !== geometry.sheet.id) continue
    for (const fragment of page.fragments) {
      if (fragment.repeatColumn || fragment.repeatRow) continue
      for (const pane of geometry.panes(viewport)) {
        if (!pane.rows.length || !pane.columns.length || pane.clip.width <= 0 || pane.clip.height <= 0) continue
        const frozenX = pane.columns[0]! < geometry.frozenColumns, frozenY = pane.rows[0]! < geometry.frozenRows,
          x = geometry.headerWidth + fragment.sourceX * z - (frozenX ? 0 : viewport.scrollLeft),
          y = geometry.headerHeight + fragment.sourceY * z - (frozenY ? 0 : viewport.scrollTop), width = fragment.rect.width / page.scale * z, height = fragment.rect.height / page.scale * z,
          visible = intersectRect({ x, y, width, height }, pane.clip)
        if (visible.width <= 0 || visible.height <= 0) continue
        dashed(x, y, x + width, y, pane.clip); dashed(x, y + height, x + width, y + height, pane.clip)
        dashed(x, y, x, y + height, pane.clip); dashed(x + width, y, x + width, y + height, pane.clip)
        if (width > 90 && height > 50) result.push({ kind: 'text', x: x + width / 2, y: y + height / 2, text: `第 ${page.sheetNumber} 页`, font: `${Math.max(16, Math.min(48, 36 * z))}px Arial`,
          color, align: 'center', baseline: 'middle', clip: pane.clip, maxWidth: Math.max(1, width - 12) })
      }
    }
  }
  return result
}
