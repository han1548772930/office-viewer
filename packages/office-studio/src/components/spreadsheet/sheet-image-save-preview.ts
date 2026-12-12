import type { InjectionKey } from 'vue'
import type { SheetImageSaveRequest } from '../../features/sheet-images/sheet-image-save.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { SpreadsheetGeometry, GridViewport } from '../../rendering/spreadsheet/layout.ts'
import { sheetSelectionOutlineCommand } from '../../rendering/spreadsheet/selection.ts'
import type { CellRange } from '../../domain/model.ts'

/** Local to one workbench. A dismissed dialog cannot clear another request's mark. */
export const SheetImageSavePreviewKey: InjectionKey<{
  set(request: SheetImageSaveRequest, column?: number): void
  range(sheetId: string, userId: string): CellRange | undefined
}> = Symbol('sheet-image-save-preview')

export function sheetImageSavePreviewCommands(geometry: SpreadsheetGeometry, viewport: GridViewport, range: CellRange): DrawCommand[] {
  const mark = { startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }
  const commands: DrawCommand[] = []
  for (const pane of geometry.panes(viewport)) {
    if (pane.clip.width <= 0 || pane.clip.height <= 0) continue
    const outline = sheetSelectionOutlineCommand(geometry, mark, viewport, pane, '#49B811', 1)
    if (outline) commands.push({ ...outline, fill: 'rgba(73, 184, 17, 0.05)' })
  }
  return commands
}
