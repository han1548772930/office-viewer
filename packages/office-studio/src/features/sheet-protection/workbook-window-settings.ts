import type { WorkbookModel } from '../../domain/model.ts'
import { normalizeNativeWorkbookWindows, type NativeWorkbookWindow } from '../../domain/workbook-views.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { workbookWindowSource } from '../../parser/workbook-window-source.ts'

function visibleWindowSheetIds(workbook: WorkbookModel): string[] {
  return workbook.sheets.filter(sheet => sheet.visible !== false
    && ![1, 2, 'hidden', 'veryHidden'].includes(sheet.metadata?.hiddenState as string | number))
    .map(sheet => sheet.id)
}

export function workbookWindows(workbook: WorkbookModel): NativeWorkbookWindow[] {
  const visible = visibleWindowSheetIds(workbook), visibleSet = new Set(visible)
  const sheetIds = new Set(workbook.sheets.map(sheet => sheet.id))
  const source = workbookWindowSource(workbook.metadata?.nativeWorkbookViews, workbook.sheets.map(sheet => sheet.id), workbook.activeSheetId)
  return source.windows.map(window => ({
    ...window,
    activeSheetId: visibleSet.has(window.activeSheetId ?? '') ? window.activeSheetId : workbook.activeSheetId,
    firstSheetId: visibleSet.has(window.firstSheetId ?? '') ? window.firstSheetId : visible[0],
    ...(window.sheetViews && { sheetViews: window.sheetViews.filter(view => sheetIds.has(view.sheetId)) }),
  }))
}

export function applyWorkbookWindows(workbook: WorkbookModel, input: unknown): boolean {
  if (workbook.nativeProtection?.flags.windows) throw new Error('工作簿窗口已保护，请先撤销窗口保护。')
  const before = workbookWindows(workbook), windows = normalizeNativeWorkbookWindows(input)
  const allowedSources = new Set(before.flatMap(window => window.sourceIndex === undefined ? [] : [window.sourceIndex]))
  const visible = new Set(visibleWindowSheetIds(workbook))
  if (windows[0]!.sourceIndex !== before[0]!.sourceIndex
    || windows.some(window => window.sourceIndex !== undefined && !allowedSources.has(window.sourceIndex))) {
    throw new Error('工作簿窗口来源身份已更改。')
  }
  if (!windows.some(window => window.visibility === undefined || window.visibility === 'visible')) {
    throw new Error('工作簿至少需要一个可见窗口。')
  }
  for (const window of windows) {
    for (const id of [window.activeSheetId, window.firstSheetId]) {
      if (id !== undefined && !visible.has(id)) throw new RangeError('窗口只能引用可见的工作表。')
    }
    if (window.sheetViews?.some(view => !workbook.sheets.some(sheet => sheet.id === view.sheetId)))
      throw new RangeError('窗口视图引用了不存在的工作表。')
  }
  windows[0]!.activeSheetId = workbook.activeSheetId
  if (equivalentModelData(before, windows)) return false
  const source = workbookWindowSource(workbook.metadata?.nativeWorkbookViews, workbook.sheets.map(sheet => sheet.id), workbook.activeSheetId)
  workbook.metadata = { ...workbook.metadata, nativeWorkbookViews: { ...source, windows } }
  return true
}
