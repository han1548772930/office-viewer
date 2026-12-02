import type { OfficeStudio } from './office-studio'
import { cloneModel } from '../domain/serialization'
import { OFFICE_EMBEDDED_SHEET_DRAWING, readOfficeEmbeddedSheetDrawing } from '../domain/office-embedded-anchor'
import { OfficeOleError } from '../domain/office-ole-attachment'
import { captureSheetClipboard } from '../features/sheet-workbench/sheet-clipboard-data'
import { sheetClipboardContent } from '../features/sheet-workbench/sheet-clipboard-content'
import type { SheetClipboardLocation, SheetClipboardPasteResult } from '../features/sheet-workbench/sheet-clipboard-types'
import { captureOfficeEmbedSnapshot } from '../features/embedding/office-embed-runtime'
import { officeEmbedStoredAnchor } from '../features/embedding/office-embed-storage'
import { officeOleClipboardIo, prepareSheetClipboardOle, sheetClipboardOleNeedsPreparation } from '../features/attachments/office-ole-clipboard-transport'
import { ComputeError } from '../compute/errors'
import { SHEET_IMAGE_COMMANDS } from '../features/sheet-images/sheet-image-commands'
import { prepareSheetClipboardHtmlImages } from '../features/sheet-images/sheet-image-html-preparation'
import { SHEET_IMAGE_MAX_COUNT } from '../features/sheet-images/sheet-image-model'
import { sheetClipboardPasteEvent } from './sheet-clipboard-events'

export const SHEET_PASTE_BY_SHORT_KEY_COMMAND = 'sheet.command.paste-by-short-key'
export interface SheetPasteByShortKeyInput { htmlContent?: string; textContent?: string; files?: readonly File[] }

/** A projection does not replace the transient clipboard or create a savepoint. */
function captureRange(api: OfficeStudio, target: SheetClipboardLocation, signal?: AbortSignal) {
  const workbook = api.getWorkbookModel(target.unitId)
  if (!workbook) throw new Error(`Workbook not found: ${target.unitId}`)
  const revision = api.getWorkbookRevision(target.unitId), userId = api.currentUserId
  const savepoint = api.editor.history.captureSavepoint(target.unitId), history = api.editor.history.units[target.unitId]
  let embedded: ReturnType<typeof captureOfficeEmbedSnapshot> | undefined
  const assertCurrent = () => {
    if (signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', 'HTML 生成已取消。')
    if (api.isDisposed || api.getWorkbookModel(target.unitId) !== workbook || api.currentUserId !== userId
      || api.getWorkbookRevision(target.unitId) !== revision || api.editor.history.units[target.unitId] !== history
      || api.editor.history.captureSavepoint(target.unitId).generation !== savepoint.generation
      || embedded && !embedded.isCurrent()) throw new ComputeError('COMPUTE_STALE_RESULT', 'HTML 来源内容、历史或权限已更改。')
    api.assertCanViewWorksheet(target.unitId, target.sheetId)
    api.assertCanViewRange(target.unitId, target.sheetId, target.range)
    api.assertCanCopyContent(target.unitId)
  }
  assertCurrent()
  const clipboard = captureSheetClipboard(workbook, target, { copyType: 'copy', revision,
    historyGeneration: savepoint.generation, userId })
  const ids = new Set(clipboard.embeddings?.flatMap(entry => {
    const anchor = readOfficeEmbeddedSheetDrawing(entry.shape.metadata)
    return anchor ? [anchor.embeddingId] : []
  }))
  if (ids.size) {
    embedded = captureOfficeEmbedSnapshot(api, workbook, 'copy', ids)
    for (const entry of clipboard.embeddings ?? []) {
      const anchor = entry.descriptor && officeEmbedStoredAnchor(embedded.model, entry.descriptor)
      if (anchor) entry.shape.metadata[OFFICE_EMBEDDED_SHEET_DRAWING] = cloneModel(anchor)
    }
  }
  assertCurrent()
  return { clipboard, assertCurrent }
}

export function generateSheetRangeHtml(api: OfficeStudio, target: SheetClipboardLocation): string {
  const captured = captureRange(api, target)
  if (sheetClipboardOleNeedsPreparation(captured.clipboard)) throw new OfficeOleError('OLE_ASYNC_REQUIRED', '来源含远程附件，请使用 generateHTMLAsync。')
  const html = sheetClipboardContent(captured.clipboard).html
  captured.assertCurrent()
  return html
}

export async function generateSheetRangeHtmlAsync(api: OfficeStudio, target: SheetClipboardLocation, signal?: AbortSignal): Promise<string> {
  const captured = captureRange(api, target, signal)
  if (sheetClipboardOleNeedsPreparation(captured.clipboard)) await prepareSheetClipboardOle(captured.clipboard,
    officeOleClipboardIo(api, target.unitId, captured.assertCurrent), signal, captured.assertCurrent)
  captured.assertCurrent()
  return sheetClipboardContent(captured.clipboard).html
}

/** Fixed facade input precedence: HTML, files when HTML contains an image, text. */
export async function pasteIntoActiveSheet(api: OfficeStudio, input: SheetPasteByShortKeyInput): Promise<boolean> {
  if (!input || typeof input !== 'object' || Array.isArray(input)
    || input.htmlContent !== undefined && typeof input.htmlContent !== 'string'
    || input.textContent !== undefined && typeof input.textContent !== 'string'
    || input.files !== undefined && (!Array.isArray(input.files) || input.files.length > SHEET_IMAGE_MAX_COUNT
      || input.files.some(file => typeof File === 'undefined' || !(file instanceof File)))) throw new TypeError('粘贴内容或文件无效。')
  if (api.editor.state.activeKind !== 'workbook') return false
  const target = api.getSelection()
  if (!target?.unitId || !target.sheetId) return false
  const unitId = target.unitId, sheetId = target.sheetId, workbook = api.getWorkbookModel(unitId)
  if (!workbook) return false
  const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId
  const generation = api.editor.history.captureSavepoint(unitId).generation, navigation = api.workbenchNavigationGeneration
  const request = { unitId, sheetId,
    range: { startRow: target.startRow, endRow: target.endRow, startCol: target.startColumn, endCol: target.endColumn },
    expectedRevision: revision, expectedHistoryGeneration: generation, host: { unitId, sheetId } }
  const assertCurrent = () => {
    if (api.isDisposed || api.editor.state.activeKind !== 'workbook' || api.activeWorkbookId !== unitId
      || api.getWorkbookModel(unitId) !== workbook || workbook.activeSheetId !== sheetId
      || api.getWorkbookRevision(unitId) !== revision || api.currentUserId !== userId
      || api.editor.history.captureSavepoint(unitId).generation !== generation
      || api.workbenchNavigationGeneration !== navigation) throw new ComputeError('COMPUTE_STALE_RESULT', '粘贴宿主、内容或用户已更改。')
    api.assertCanViewRange(unitId, sheetId, request.range)
    api.assertCanEditRange(unitId, sheetId, request.range)
  }
  assertCurrent()
  const { htmlContent: html, textContent: text, files } = input
  if (files?.length && (!html || /<img\b/i.test(html))) {
    const before = sheetClipboardPasteEvent(api, request, { text, html })
    api.events.emit('BeforeClipboardPaste', before)
    if (before.cancel) return false
    assertCurrent()
    const changed = await api.executeCommand(SHEET_IMAGE_COMMANDS.insertFloat,
      { ...request, files, row: request.range.startRow, column: request.range.startCol })
    if (changed) api.publishObserverEvent('ClipboardPasted', () => sheetClipboardPasteEvent(api, request, { text, html }))
    return changed
  }
  if (!html && !text) return false
  const prepared = html ? await prepareSheetClipboardHtmlImages(html, { current: () => { assertCurrent(); return true } }) : undefined
  assertCurrent()
  const result = await api.executeCommand<unknown, SheetClipboardPasteResult>(`${SHEET_PASTE_BY_SHORT_KEY_COMMAND}-async`,
    { ...request, ...(prepared === undefined ? {} : { html: prepared }), ...(text === undefined ? {} : { text }) })
  return result.accepted
}
