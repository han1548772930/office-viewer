import type { OfficeStudio } from './office-studio'
import { FRange, FWorkbook, FWorksheet } from './facade'
import type { ApiEventMap } from './events'
import type { SheetClipboardLocation } from '../features/sheet-workbench/sheet-clipboard-types'

/** Events describe the captured target, including when observers change focus. */
export function sheetClipboardChangeEvent(api: OfficeStudio, target: SheetClipboardLocation,
  content: { plain: string; html: string }): ApiEventMap['BeforeClipboardChange'] {
  const worksheet = new FWorksheet(api, target.unitId, target.sheetId)
  return { workbook: new FWorkbook(api, target.unitId), worksheet, fromSheet: worksheet,
    fromRange: new FRange(api, target.unitId, target.sheetId, {
      startRow: target.range.startRow, endRow: target.range.endRow,
      startColumn: target.range.startCol, endColumn: target.range.endCol,
    }), text: content.plain, html: content.html }
}

export function sheetClipboardPasteEvent(api: OfficeStudio, target: SheetClipboardLocation,
  content: { text?: string; html?: string }): ApiEventMap['BeforeClipboardPaste'] {
  return { workbook: new FWorkbook(api, target.unitId), worksheet: new FWorksheet(api, target.unitId, target.sheetId),
    ...(content.text === undefined ? {} : { text: content.text }),
    ...(content.html === undefined ? {} : { html: content.html }) }
}

/** File decoding starts only after the cancellable event and captured-host checks. */
export async function pasteSheetClipboardFiles(api: OfficeStudio, target: SheetClipboardLocation,
  content: { text?: string; html?: string }, assertCurrent: () => void,
  paste: () => Promise<boolean>): Promise<boolean> {
  const captured = { ...target, range: { ...target.range } }, eventContent = { ...content }
  const check = () => {
    assertCurrent()
    api.assertCanViewRange(captured.unitId, captured.sheetId, captured.range)
    api.assertCanEditRange(captured.unitId, captured.sheetId, captured.range)
  }
  check()
  const before = sheetClipboardPasteEvent(api, captured, eventContent)
  api.events.emit('BeforeClipboardPaste', before)
  if (before.cancel) return false
  check()
  const changed = await paste()
  // A successful command owns its committed target even if an observer navigates afterwards.
  if (changed) api.publishObserverEvent('ClipboardPasted', () => sheetClipboardPasteEvent(api, captured, eventContent))
  return changed
}
