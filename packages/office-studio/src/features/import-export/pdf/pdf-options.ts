import type { DocumentDrawingHost, DocumentDrawingRef } from '../../../domain/document-shapes.ts'
import { normalizeDocumentDrawingHost } from '../../document/shapes/document-shape-model.ts'
import { selectionCollapsed, type DocumentSelection, type DocumentPoint } from '../../document/model/document-model.ts'
import { assertDocumentTableViewSelectionShape, cloneDocumentSelection } from '../../document/model/document-table-selection.ts'
import type { SheetPrintSettings, SheetPrintSelection } from '../../../domain/sheet-print.ts'
import type { DocumentPrintSettings } from '../../document/printing/document-print-task.ts'
import { normalizeDocumentPrintSettings } from '../../document/printing/document-print-task.ts'
import { assertDocumentWatermarkJson } from '../../document/watermark/document-watermark-model.ts'
import { normalizeSheetPrintRange, normalizeSheetPrintSettings } from '../../sheet-print/sheet-print-model.ts'
import { isPdfPlainRecord } from './pdf-protocol.ts'
import { WasmProtocolError } from '../../../platform/wasm/task-protocol.ts'
import type { PdfFormDesignField } from '../../pdf/pdf-form-model.ts'
import type { PdfDestination } from '../../pdf/pdf-destination.ts'

/** A repeated header/footer drawing can be restricted to one physical page (zero-based). */
export type OfficePdfDrawingSelection = DocumentDrawingRef & {
  readonly instance?: { readonly page: number; readonly key?: string }
}

export interface OfficePdfOptions {
  dpr?: 1 | 2 | 3 | 4
  /** Include searchable runs from the prepared print scene. */
  searchableText?: boolean
  /** Preserve external links on printed text runs. */
  hyperlinks?: boolean
  /** PDF/A-2b appearance archive. Interactive objects cannot survive this operation. */
  archive?: boolean
  /** Targets are one-based physical page numbers after selection, copies and reordering. */
  bookmarks?: readonly { readonly page: number; readonly title: string; readonly destination?: PdfDestination }[]
  /** Use decimal one-based output page numbers as widget pageIds. */
  formFields?: readonly PdfFormDesignField[]
  sheetSettings?: SheetPrintSettings
  selections?: readonly SheetPrintSelection[]
  documentSettings?: Partial<DocumentPrintSettings>
  /** Mutually exclusive source coordinates for selection-scoped Docs output. */
  documentSelection?: DocumentSelection
  listSelectionRanges?: readonly DocumentSelection[]
  drawingSelection?: readonly OfficePdfDrawingSelection[]
  selectionHost?: DocumentDrawingHost
}

function selectionPoint(value: unknown): asserts value is DocumentPoint {
  if (!isPdfPlainRecord(value) || typeof value.blockId !== 'string' || !value.blockId.trim()
    || Object.keys(value).some(key => !['blockId', 'row', 'col', 'cellBlockId', 'offset', 'pageAffinity', 'bidiAffinity'].includes(key))
    || !Number.isSafeInteger(value.offset) || Number(value.offset) < 0
    || (value.row === undefined) !== (value.col === undefined)
    || [value.row, value.col, value.pageAffinity].some(n => n !== undefined && (!Number.isSafeInteger(n) || Number(n) < 0))
    || value.cellBlockId !== undefined && (typeof value.cellBlockId !== 'string' || !value.cellBlockId.trim())
    || value.bidiAffinity !== undefined && value.bidiAffinity !== 'leading' && value.bidiAffinity !== 'trailing') {
    throw new TypeError('PDF 文档选区坐标无效。')
  }
}

function documentSelection(value: unknown, allowEmptyParagraph = false): DocumentSelection {
  if (!isPdfPlainRecord(value) || Object.keys(value).some(key => !['anchor', 'focus', 'tableSelection'].includes(key))) {
    throw new TypeError('PDF 文档选区无效。')
  }
  selectionPoint(value.anchor)
  selectionPoint(value.focus)
  const result: DocumentSelection = { anchor: value.anchor, focus: value.focus }
  if (value.tableSelection !== undefined) {
    const table = value.tableSelection as NonNullable<DocumentSelection['tableSelection']>
    assertDocumentTableViewSelectionShape(table)
    result.tableSelection = table
  }
  if (!allowEmptyParagraph && selectionCollapsed(result)) throw new TypeError('PDF 文档选区为空。')
  return cloneDocumentSelection(result)
}

function drawingSelection(value: unknown): OfficePdfDrawingSelection[] {
  if (!Array.isArray(value) || !value.length) throw new TypeError('PDF 绘图选区为空。')
  const seen = new Set<string>()
  return Array.from(value, (item): OfficePdfDrawingSelection => {
    if (!isPdfPlainRecord(item) || Object.keys(item).some(key => !['kind', 'id', 'instance'].includes(key)) || typeof item.id !== 'string' || !item.id.trim()
      || item.kind !== 'shape' && item.kind !== 'image' && item.kind !== 'chart' && item.kind !== 'group') {
      throw new TypeError('PDF 绘图选区无效。')
    }
    const key = `${item.kind}:${item.id}`
    if (seen.has(key)) throw new TypeError('PDF 绘图选区重复。')
    seen.add(key)
    const ref: DocumentDrawingRef = { kind: item.kind, id: item.id }
    const occurrence = item.instance
    if (occurrence === undefined) return ref
    if (!isPdfPlainRecord(occurrence) || Object.keys(occurrence).some(name => name !== 'page' && name !== 'key')
      || typeof occurrence.page !== 'number' || !Number.isSafeInteger(occurrence.page) || occurrence.page < 0
      || occurrence.key !== undefined && (typeof occurrence.key !== 'string' || !occurrence.key.trim())) {
      throw new TypeError('PDF 绘图实例无效。')
    }
    return { ...ref, instance: { page: occurrence.page, ...(occurrence.key === undefined ? {} : { key: occurrence.key }) } }
  })
}

/** Validate before allocating a render host, worker, media or page raster. */
export function normalizeOfficePdfOptions(value: unknown, kind: 'workbook' | 'document'): OfficePdfOptions {
  try {
    assertDocumentWatermarkJson(value, true, 32 * 1024 * 1024)
    if (!isPdfPlainRecord(value) || Object.keys(value).some(key => !['dpr', 'searchableText', 'hyperlinks', 'archive', 'bookmarks', 'formFields', 'sheetSettings', 'selections', 'documentSettings', 'documentSelection', 'listSelectionRanges', 'drawingSelection', 'selectionHost'].includes(key))
      || kind === 'workbook' && value.documentSettings !== undefined
      || kind === 'document' && (value.sheetSettings !== undefined || value.selections !== undefined)) throw new TypeError('PDF 设置字段与文档类型不匹配。')
    const result: OfficePdfOptions = {}
    for (const key of ['searchableText', 'hyperlinks', 'archive'] as const) {
      if (value[key] === undefined) continue
      if (typeof value[key] !== 'boolean') throw new TypeError('PDF 搜索与链接选项需要布尔值。')
      result[key] = value[key]
    }
    if (result.archive && (result.hyperlinks || value.bookmarks !== undefined || value.formFields !== undefined)) {
      throw new TypeError('归档影像不保留交互式链接、目录或表单，请单独导出。')
    }
    if (value.bookmarks !== undefined) {
      if (!Array.isArray(value.bookmarks) || !value.bookmarks.length || value.bookmarks.length > 4000
        || value.bookmarks.some(entry => !isPdfPlainRecord(entry) || typeof entry.page !== 'number' || !Number.isSafeInteger(entry.page)
          || entry.page < 1 || entry.page > 4000 || typeof entry.title !== 'string' || !entry.title.trim())) throw new TypeError('PDF 目录项无效。')
      result.bookmarks = structuredClone(value.bookmarks)
    }
    if (value.formFields !== undefined) {
      if (!Array.isArray(value.formFields) || !value.formFields.length || value.formFields.length > 1024) throw new TypeError('PDF 表单字段无效。')
      result.formFields = structuredClone(value.formFields)
    }
    if (value.dpr !== undefined) {
      if (value.dpr !== 1 && value.dpr !== 2 && value.dpr !== 3 && value.dpr !== 4) throw new TypeError('PDF DPR 无效。')
      result.dpr = value.dpr
    }
    if (value.sheetSettings !== undefined) result.sheetSettings = normalizeSheetPrintSettings(value.sheetSettings)
    if (value.documentSettings !== undefined) result.documentSettings = normalizeDocumentPrintSettings(value.documentSettings)
    if (result.documentSettings?.scope === 'selection') {
      if ([value.documentSelection, value.drawingSelection, value.listSelectionRanges].filter(item => item !== undefined).length !== 1) throw new TypeError('请选择一类要导出的文档内容。')
      if (value.documentSelection !== undefined) result.documentSelection = documentSelection(value.documentSelection)
      else if (value.listSelectionRanges !== undefined) {
        const ranges = value.listSelectionRanges
        if (!Array.isArray(ranges) || !ranges.length) throw new TypeError('PDF 列表选区为空。')
        result.listSelectionRanges = ranges.map(item => {
          const range = documentSelection(item, true)
          if (range.tableSelection || range.anchor.offset !== 0 || range.anchor.blockId !== range.focus.blockId) throw new TypeError('PDF 列表选区需要完整段落。')
          return range
        })
      } else result.drawingSelection = drawingSelection(value.drawingSelection)
      if (value.selectionHost !== undefined) {
        result.selectionHost = normalizeDocumentDrawingHost(value.selectionHost)
        if (result.selectionHost.kind !== 'note' && (!isPdfPlainRecord(value.documentSettings) || value.documentSettings.currentPage === undefined)) {
          throw new TypeError('页眉页脚及注释分隔区选印需要物理页号。')
        }
      }
    } else if (value.documentSelection !== undefined || value.listSelectionRanges !== undefined || value.drawingSelection !== undefined || value.selectionHost !== undefined) {
      throw new TypeError('指定文档选区时需要使用选区导出。')
    }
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
