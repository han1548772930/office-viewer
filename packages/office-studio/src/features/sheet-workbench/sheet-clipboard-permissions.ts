import type { CellRange, WorkbookModel } from '../../domain/model.ts'
import { compactSheetClipboardRanges, sheetClipboardChangedSheetRanges } from './sheet-clipboard-changes.ts'
import { sheetClipboardWorkbookResourceChangedRanges } from './sheet-clipboard-workbook-resources.ts'
import { assertSheetRangesEditable } from './sheet-range-command.ts'
import { canNativeWorkbookStructure } from '../sheet-protection/workbook-native-capabilities.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'

export function assertSheetClipboardStructureEditable(current: WorkbookModel, candidate: WorkbookModel,
  addedSheets: ReadonlySet<string>, removedSheets: ReadonlySet<string>): void {
  const before = new Set(current.sheets.map(sheet => sheet.id)), after = new Set(candidate.sheets.map(sheet => sheet.id))
  if (current.id !== candidate.id || before.size !== current.sheets.length || after.size !== candidate.sheets.length
    || [...after].some(id => !before.has(id) && !addedSheets.has(id)) || [...before].some(id => !after.has(id) && !removedSheets.has(id))
    || [...addedSheets].some(id => before.has(id) || !after.has(id)) || [...removedSheets].some(id => !before.has(id) || after.has(id))) {
    throw new Error('剪贴板候选与当前工作簿结构不一致。')
  }
  if (!canNativeWorkbookStructure(current) && (addedSheets.size || removedSheets.size || !equivalentModelData(current.externalLinks, candidate.externalLinks))) {
    throw new Error('工作簿结构已保护，不能修改粘贴所依赖的工作表或外部链接。')
  }
}

/** Validate the actual replacement against current permissions, including a recent-paste restoration. */
export function assertSheetClipboardWorkbookChangesEditable(
  current: WorkbookModel, candidate: WorkbookModel, userId: string,
  addedSheets: ReadonlySet<string> = new Set(),
  removedSheets: ReadonlySet<string> = new Set(),
): Record<string, CellRange[]> {
  assertSheetClipboardStructureEditable(current, candidate, addedSheets, removedSheets)
  const changed = sheetClipboardWorkbookResourceChangedRanges(current, candidate)
  for (const id of [...addedSheets, ...removedSheets]) delete changed[id]
  for (const before of current.sheets) {
    const after = candidate.sheets.find(sheet => sheet.id === before.id)
    if (!after) continue
    const ranges = compactSheetClipboardRanges([...(changed[before.id] ?? []), ...sheetClipboardChangedSheetRanges(before, after)])
    if (!ranges.length) { delete changed[before.id]; continue }
    assertSheetRangesEditable(before, ranges, userId)
    changed[before.id] = ranges
  }
  return changed
}
