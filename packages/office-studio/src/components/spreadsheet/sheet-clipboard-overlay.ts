import type { CellRange } from '../../domain/model.ts'
import type { SheetPasteMode } from '../../features/sheet-workbench/sheet-paste.ts'
import { type GridRange, type GridViewport, type SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'

export interface SheetClipboardPasteOptionsView { clipboardId?: string; range: CellRange; mode: SheetPasteMode }

export const SHEET_CLIPBOARD_PASTE_OPTIONS = [
  { mode: 'all', label: '全部粘贴', translationKey: 'sheet.context-menu.paste' },
  { mode: 'values', label: '仅粘贴值', translationKey: 'sheet.context-menu.paste-values' },
  { mode: 'formats', label: '仅粘贴格式', translationKey: 'sheet.context-menu.paste-formats' },
  { mode: 'columnWidths', label: '仅粘贴列宽', translationKey: 'sheet.context-menu.paste-column-widths' },
  { mode: 'exceptBorders', label: '仅粘贴边框以外内容', translationKey: 'sheet.context-menu.paste-except-borders' },
  { mode: 'formulas', label: '仅粘贴公式', translationKey: 'sheet.context-menu.paste-formulas' },
  { mode: 'comments', label: '仅粘贴批注和评论', translationKey: 'sheet.context-menu.paste-comments' },
  { mode: 'link', label: '粘贴链接', translationKey: 'sheet.context-menu.paste-link' },
] as const satisfies readonly { mode: SheetPasteMode; label: string; translationKey: string }[]

export function sheetClipboardGridRange(range: CellRange): GridRange {
  return { startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }
}

/** Anchor only to the visible endpoint in its actual frozen/scrolling pane, using CSS-pixel geometry. */
export function sheetClipboardOverlayPosition(geometry: SpreadsheetGeometry, viewport: GridViewport, range?: CellRange, kind: 'paste' | 'fill' = 'paste'): { left: number; top: number } | undefined {
  const width = 44, height = 24, margin = 2
  if (!range || !Number.isSafeInteger(range.endRow) || !Number.isSafeInteger(range.endCol)
    || range.endRow < 0 || range.endCol < 0 || range.endRow >= geometry.rows.count || range.endCol >= geometry.columns.count
    || ![viewport.width, viewport.height, viewport.scrollLeft, viewport.scrollTop].every(Number.isFinite)
    || !Number.isFinite(viewport.zoom) || viewport.zoom <= 0
    || viewport.width < geometry.headerWidth + width + margin * 2 || viewport.height < geometry.headerHeight + height + margin * 2) return undefined
  const pane = geometry.panes(viewport).find(candidate => candidate.clip.width > 0 && candidate.clip.height > 0
    && candidate.rows.includes(range.endRow) && candidate.columns.includes(range.endCol))
  if (!pane) return undefined
  const rect = geometry.cellRect(range.endRow, range.endCol, viewport, false), clip = pane.clip
  if (rect.width <= 0 || rect.height <= 0 || rect.x >= clip.x + clip.width || rect.x + rect.width <= clip.x
    || rect.y >= clip.y + clip.height || rect.y + rect.height <= clip.y) return undefined
  if (kind === 'paste') {
    // ClipboardPopupMenu reserves 50px at the far edge and moves back 100px on overflow.
    const endX = rect.x + rect.width, endY = rect.y + rect.height
    const x = endX + 50 <= viewport.width ? endX : viewport.width - 100
    const y = endY + 50 <= viewport.height ? endY : viewport.height - 100
    if (x < 50 || y < 30) return undefined
    return { left: x + margin, top: y + margin }
  }
  return {
    left: Math.max(geometry.headerWidth + margin, Math.min(rect.x + rect.width + margin, viewport.width - width - margin)),
    top: Math.max(geometry.headerHeight + margin, Math.min(rect.y + rect.height + margin, viewport.height - height - margin)),
  }
}
