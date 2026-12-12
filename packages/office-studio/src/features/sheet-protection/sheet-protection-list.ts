import type { CellRange, SpreadsheetSheet } from '../../domain/model.ts'
import { canViewProtectedRanges, canViewWorksheetProtection, formatProtectionRange } from './range-protection.ts'

export interface SheetProtectionListItem {
  sheetId: string
  ruleId: string
  permissionId: string
  kind: 'worksheet' | 'range'
  label: string
  description?: string
  owner: string
  ranges: CellRange[]
}

export function sheetProtectionList(sheets: readonly SpreadsheetSheet[], currentSheetId: string, all: boolean,
  userId: string, readable: (sheetId: string, ranges: readonly CellRange[]) => boolean): SheetProtectionListItem[] {
  const result: SheetProtectionListItem[] = []
  for (const sheet of sheets) {
    if ((!all && sheet.id !== currentSheetId) || sheet.visible === false || !canViewWorksheetProtection(sheet, userId)) continue
    const allowed = (ranges: CellRange[]) => canViewProtectedRanges(sheet, ranges, userId) && readable(sheet.id, ranges)
    for (const rule of sheet.rangeProtectionRules ?? []) {
      if (!allowed(rule.ranges)) continue
      result.push({ sheetId: sheet.id, ruleId: rule.id, permissionId: rule.permissionId, kind: 'range',
        label: `${sheet.name}(${rule.ranges.map(formatProtectionRange).join(',')})`, description: rule.description,
        owner: rule.ownerUserId, ranges: rule.ranges.map(range => ({ ...range })) })
    }
    const rule = sheet.worksheetProtection
    if (rule) {
      const ranges = [{ startRow: 0, startCol: 0, endRow: (sheet.rowCount ?? 1048576) - 1, endCol: (sheet.columnCount ?? 16384) - 1 }]
      if (allowed(ranges)) result.push({ sheetId: sheet.id, ruleId: rule.id, permissionId: rule.permissionId,
        kind: 'worksheet', label: sheet.name, description: rule.description, owner: rule.ownerUserId, ranges })
    }
  }
  return result
}

export function isWholeSheetProtection(ranges: readonly CellRange[], sheet: Pick<SpreadsheetSheet, 'rowCount' | 'columnCount'>): boolean {
  const range = ranges[0]
  return ranges.length === 1 && !!range && range.startRow === 0 && range.startCol === 0
    && range.endRow === (sheet.rowCount ?? 1048576) - 1 && range.endCol === (sheet.columnCount ?? 16384) - 1
}
