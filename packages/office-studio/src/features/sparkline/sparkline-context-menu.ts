import type { CellRange } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { parseSparklineReference } from './sparkline-reference.ts'

export interface SparklineContextCapability { visible: boolean; canEdit: boolean; canDelete: boolean; canDeleteGroup: boolean }
/** ONLYOFFICE web-apps f79972a4, DocumentHolderExt.js, exposes both selected and group removal. */
export function sparklineContextCapability(sheet: ExcelSheetView, ranges: readonly CellRange[], primary: string, userId: string, sheets: readonly ExcelSheetView[] = [sheet]): SparklineContextCapability {
  const hidden = { visible: false, canEdit: false, canDelete: false, canDeleteGroup: false }
  if (!sheet.cells[primary]?.sparkline || ranges.length !== 1 || !canViewWorksheetProtection(sheet, userId)) return hidden
  const members = Object.entries(sheet.cells).flatMap(([address, cell]) => {
    const reference = cell.sparkline && parseSparklineReference(address)
    return reference ? [{ spec: cell.sparkline!, address, range: reference.range }] : []
  })
  const picked = members.filter(member => ranges.some(range => member.range.startRow >= range.startRow && member.range.endRow <= range.endRow
    && member.range.startCol >= range.startCol && member.range.endCol <= range.endCol))
  const selected = picked.find(member => member.address === primary)
  if (!selected || !canViewProtectedRanges(sheet, [selected.range], userId)) return hidden
  const groupKeys = new Set(picked.map(member => member.spec.groupId ?? `ungrouped:${member.address}`))
  const groups = members.filter(member => groupKeys.has(member.spec.groupId ?? `ungrouped:${member.address}`))
  const writable = canEditWorksheetProtection(sheet, userId)
  const canModify = (targets: CellRange[]) => writable && canViewProtectedRanges(sheet, targets, userId) && canEditProtectedRanges(sheet, targets, userId)
  const canDelete = canModify(picked.map(member => member.range))
  const canDeleteGroup = canModify(groups.map(member => member.range))
  const canEdit = canDeleteGroup && groups.every(member => {
    const reference = parseSparklineReference(member.spec.sourceRange)
    const source = reference && (reference.sheetName === undefined ? sheet : sheets.find(sheet => sheet.id === reference.sheetName || sheet.name.toLocaleLowerCase() === reference.sheetName!.toLocaleLowerCase()))
    return !!source && canViewWorksheetProtection(source, userId) && canViewProtectedRanges(source, [reference!.range], userId)
  })
  return { visible: true, canDelete, canDeleteGroup, canEdit }
}
