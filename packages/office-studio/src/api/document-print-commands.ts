import type { OfficeStudio } from './office-studio'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model'
import { DOCUMENT_PRINT_COMMAND, normalizeDocumentPrintSettings, type DocumentPrintSettings } from '../features/document/printing/document-print-task'
import { requestDocumentPrintEditor } from './document-print-editors'

export interface DocumentPrintCommandParams { unitId?: string; settings?: Partial<DocumentPrintSettings> }
export function assertDocumentPrintCommandParams(raw: unknown): asserts raw is DocumentPrintCommandParams | undefined {
  assertDocumentWatermarkJson(raw, true)
  if (raw === undefined) return
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || Object.keys(raw).some(key => key !== 'unitId' && key !== 'settings')) throw new TypeError('文档打印请求无效。')
  const value = raw as Record<string, unknown>
  if (value.unitId !== undefined && (typeof value.unitId !== 'string' || !value.unitId.trim())) throw new TypeError('文档打印目标无效。')
  if (value.settings !== undefined) normalizeDocumentPrintSettings(value.settings as Partial<DocumentPrintSettings>)
}
export function registerDocumentPrintCommand(api: OfficeStudio): void {
  api.registerCommand<unknown, boolean>(DOCUMENT_PRINT_COMMAND, raw => {
    assertDocumentPrintCommandParams(raw)
    return requestDocumentPrintEditor(api, raw?.unitId ?? api.activeDocumentId, raw?.settings)
  })
}
