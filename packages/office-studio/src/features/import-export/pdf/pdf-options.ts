import type { SheetPrintSettings, SheetPrintSelection } from '../../../domain/sheet-print.ts'
import type { DocumentPrintSettings } from '../../document/printing/document-print-task.ts'
import { normalizeDocumentPrintSettings } from '../../document/printing/document-print-task.ts'
import { assertDocumentWatermarkJson } from '../../document/watermark/document-watermark-model.ts'
import { normalizeSheetPrintRange, normalizeSheetPrintSettings } from '../../sheet-print/sheet-print-model.ts'
import { isPdfPlainRecord } from './pdf-protocol.ts'
import { WasmProtocolError } from '../../../platform/wasm/task-protocol.ts'

export interface OfficePdfOptions {
  dpr?: 1 | 2 | 3 | 4
  sheetSettings?: SheetPrintSettings
  selections?: readonly SheetPrintSelection[]
  documentSettings?: Partial<DocumentPrintSettings>
}

/** Validate before allocating a render host, worker, media or page raster. */
export function normalizeOfficePdfOptions(value: unknown, kind: 'workbook' | 'document'): OfficePdfOptions {
  try {
    assertDocumentWatermarkJson(value, true, 32 * 1024 * 1024)
    if (!isPdfPlainRecord(value) || Object.keys(value).some(key => !['dpr', 'sheetSettings', 'selections', 'documentSettings'].includes(key))
      || kind === 'workbook' && value.documentSettings !== undefined
      || kind === 'document' && (value.sheetSettings !== undefined || value.selections !== undefined)) throw new TypeError('PDF 设置字段与文档类型不匹配。')
    const result: OfficePdfOptions = {}
    if (value.dpr !== undefined) {
      if (value.dpr !== 1 && value.dpr !== 2 && value.dpr !== 3 && value.dpr !== 4) throw new TypeError('PDF DPR 无效。')
      result.dpr = value.dpr
    }
    if (value.sheetSettings !== undefined) result.sheetSettings = normalizeSheetPrintSettings(value.sheetSettings)
    if (value.documentSettings !== undefined) result.documentSettings = normalizeDocumentPrintSettings(value.documentSettings)
    if (value.selections !== undefined) {
      if (!Array.isArray(value.selections) || value.selections.length > 2048) throw new TypeError('PDF 工作表选区超过预算。')
      result.selections = value.selections.map(entry => {
        if (!isPdfPlainRecord(entry) || Object.keys(entry).length !== 2 || typeof entry.sheetId !== 'string'
          || !entry.sheetId.trim() || entry.sheetId.length > 1024 || !Array.isArray(entry.ranges) || !entry.ranges.length || entry.ranges.length > 1024) {
          throw new TypeError('PDF 工作表选区无效。')
        }
        return { sheetId: entry.sheetId, ranges: entry.ranges.map(normalizeSheetPrintRange) }
      })
    }
    return result
  } catch (error) {
    throw new WasmProtocolError('EXPORT_INVALID_INPUT', 'PDF 页面设置无效。', error instanceof Error ? error.message : String(error))
  }
}
