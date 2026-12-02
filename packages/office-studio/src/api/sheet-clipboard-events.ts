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
