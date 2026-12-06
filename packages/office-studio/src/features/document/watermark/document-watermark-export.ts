import { assertDocumentWatermarkPreparation, DocumentWatermarkPreparationError, type DocumentWatermarkPreparationOptions } from './document-watermark-preparation'
export { assertDocumentWatermarkPreparation, DocumentWatermarkPreparationError } from './document-watermark-preparation'
export type { DocumentWatermarkPreparationOptions } from './document-watermark-preparation'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentWatermarkModel } from '../../../domain/document-watermark'
import { assertDocumentWatermarkSections, normalizeDocumentWatermark } from './document-watermark-model'
import { documentSectionIds } from '../services/section-header-footer'
import { prepareSheetWatermarkOfficeTile, prepareSheetWatermarkRasterTile, type SheetWatermarkOfficeTile, type SheetWatermarkRasterTile } from '../../sheet-watermark/sheet-watermark-raster'
import { sheetWatermarkAuthorFingerprint } from '../../sheet-watermark/sheet-watermark-export'
import { prepareDocumentWatermarkPageAnchors, type DocumentWatermarkPageAnchorPlan } from './document-watermark-page-anchors'
import type { DocumentWatermarkNoteBreakProjection } from './document-watermark-note-break-projection'

export interface DocumentWatermarkExportModel extends DocumentModel {
  /** Detached writer input only. Never write to content/history/snapshots. */
  officeDocumentWatermarkTiles?: Array<{ ruleId: string; tile: SheetWatermarkOfficeTile & { authorFingerprint: string } }>
  officeDocumentWatermarkPageAnchors?: DocumentWatermarkPageAnchorPlan
  officeDocumentNoteBreakProjections?: DocumentWatermarkNoteBreakProjection[]
}
function authorFor(model: DocumentModel): DocumentWatermarkModel | undefined {
  const descriptor = Object.getOwnPropertyDescriptor(model, 'watermark')
  if (descriptor && (!('value' in descriptor) || !descriptor.enumerable)) throw new TypeError('文档作者水印不能是访问器或隐藏字段。')
  if (descriptor?.value === undefined) return undefined
  const author = normalizeDocumentWatermark(descriptor.value)
  assertDocumentWatermarkSections(author, documentSectionIds(model))
  return author.rules.length ? author : undefined
}
export async function prepareDocumentWatermarkExport(model: DocumentModel, options: DocumentWatermarkPreparationOptions): Promise<DocumentWatermarkExportModel> {
  assertDocumentWatermarkPreparation(options)
  const author = authorFor(model)
  const { officeDocumentWatermarkTiles: _old, officeDocumentWatermarkPageAnchors: _oldAnchors,
    officeDocumentNoteBreakProjections: _oldNoteBreaks, ...candidate } = model as DocumentWatermarkExportModel
  if (!author) {
    const plan = await prepareDocumentWatermarkPageAnchors(candidate, { version: 1, rules: [] }, options)
    assertDocumentWatermarkPreparation(options)
    return plan.noteBreakProjections?.length ? { ...candidate, officeDocumentNoteBreakProjections: plan.noteBreakProjections } : candidate
  }
  let sourceBytes = new TextEncoder().encode(JSON.stringify(author)).byteLength * 4
  const tiles: NonNullable<DocumentWatermarkExportModel['officeDocumentWatermarkTiles']> = []
  for (const rule of author.rules) {
    assertDocumentWatermarkPreparation(options)
    if (sourceBytes >= options.maxWorkingBytes) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印来源和派生媒体超过 Office 准备内存预算。')
    const prepared = await prepareSheetWatermarkOfficeTile(rule.watermark, { ...options, signal: options.signal, user: options.user,
      current: () => { assertDocumentWatermarkPreparation(options); return true }, maxWorkingBytes: options.maxWorkingBytes - sourceBytes })
    assertDocumentWatermarkPreparation(options)
    rule.watermark = prepared.watermark
    sourceBytes += (prepared.tile.source.length + JSON.stringify(prepared.watermark).length) * 4
    if (sourceBytes >= options.maxWorkingBytes) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印来源和 PNG 超过 Office 准备内存预算。')
    const authorFingerprint = await sheetWatermarkAuthorFingerprint(prepared.watermark, () => assertDocumentWatermarkPreparation(options))
    tiles.push({ ruleId: rule.id, tile: { ...prepared.tile, authorFingerprint } })
  }
  assertDocumentWatermarkPreparation(options)
  normalizeDocumentWatermark(author) // Prepared remote media must also fit the aggregate author budget.
  const pageAnchors = await prepareDocumentWatermarkPageAnchors(candidate, author, options)
  assertDocumentWatermarkPreparation(options)
  return { ...candidate, watermark: author, officeDocumentWatermarkTiles: tiles, officeDocumentWatermarkPageAnchors: pageAnchors }
}

export interface PreparedDocumentWatermarkRaster {
  author?: DocumentWatermarkModel; tiles: ReadonlyMap<string, SheetWatermarkRasterTile>; residentBytes: number; dispose(): void
}
/** Printing and DOCX share the same font/media/raster preparation; printing
 * borrows Canvas tiles, while native export encodes them into writer DTOs. */
export async function prepareDocumentWatermarkRaster(model: DocumentModel, options: DocumentWatermarkPreparationOptions): Promise<PreparedDocumentWatermarkRaster> {
  assertDocumentWatermarkPreparation(options)
  const author = authorFor(model), tiles = new Map<string, SheetWatermarkRasterTile>()
  let disposed = false, residentBytes = 0
  const dispose = () => { if (disposed) return; disposed = true; for (const tile of tiles.values()) tile.canvas.width = tile.canvas.height = 1; tiles.clear() }
  try {
    for (const rule of author?.rules ?? []) {
      assertDocumentWatermarkPreparation(options)
      const prepared = await prepareSheetWatermarkRasterTile(rule.watermark, { ...options, signal: options.signal, user: options.user,
        current: () => { assertDocumentWatermarkPreparation(options); return !disposed }, maxWorkingBytes: options.maxWorkingBytes - residentBytes })
      tiles.set(rule.id, prepared.tile); rule.watermark = prepared.watermark
      residentBytes += prepared.tile.canvas.width * prepared.tile.canvas.height * 4
      if (residentBytes > options.maxWorkingBytes) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印光栅超过打印内存预算。')
    }
    assertDocumentWatermarkPreparation(options)
    if (author) normalizeDocumentWatermark(author)
    return { author, tiles, residentBytes, dispose }
  } catch (error) { dispose(); throw error }
}
