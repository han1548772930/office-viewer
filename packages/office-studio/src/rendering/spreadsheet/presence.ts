import type { CellRange } from '../../domain/model'
import type { OfficePresenceMember } from '../../features/collaboration/office-presence-value'
import { appendOfficePresenceLabel, officePresenceColor } from '../../features/collaboration/office-presence-style'
import type { DrawCommand } from '../contracts'
import type { GridViewport, SpreadsheetGeometry } from './layout'
import { sheetRangeDashedOutlineCommands } from './selection'

export function appendSheetPresence(commands: DrawCommand[], geometry: SpreadsheetGeometry, viewport: GridViewport,
  members: readonly OfficePresenceMember[], canView: (range: CellRange) => boolean): void {
  if (!members.length) return
  const panes = geometry.panes(viewport)
  for (const member of members) {
    const position = member.value?.position
    if (position?.kind !== 'sheet' || position.sheetId !== geometry.sheet.id) continue
    const range = position.range
    if (range.endRow >= geometry.sheet.rowCount || range.endCol >= geometry.sheet.columnCount || !canView(range)) continue
    const color = officePresenceColor(member.userId)
    commands.push(...sheetRangeDashedOutlineCommands(geometry, { startRow: range.startRow, endRow: range.endRow,
      startColumn: range.startCol, endColumn: range.endCol }, viewport, color))
    const pane = panes.find(pane => pane.rows.includes(range.startRow) && pane.columns.includes(range.startCol))
    if (pane) appendOfficePresenceLabel(commands, member.displayName, color, geometry.cellRect(range.startRow, range.startCol, viewport, false), pane.clip)
  }
}
