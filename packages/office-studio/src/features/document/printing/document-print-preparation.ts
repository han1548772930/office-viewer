import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutPage } from '../layout/document-layout-types'
import type { SheetWatermarkRasterTile } from '../../sheet-watermark/sheet-watermark-raster'
import { prepareDocumentOutputFonts } from '../services/document-output-fonts'
import { documentDrawingEffectiveProperties } from '../shapes/document-drawing-state'
import { cloneDocument } from '../model/document-model'
import { createTextMeasurer } from '../layout/document-layout'
import { prepareDocumentTextLayout } from '../layout/document-text-preparation'
import { DocumentFontRegistry } from '../fonts/document-font-registry'
import { prepareDocumentWatermarkRaster, type PreparedDocumentWatermarkRaster } from '../watermark/document-watermark-export'
import { documentWatermarkRulesForPage } from '../watermark/document-watermark'
import { prepareSheetWatermarkRasterTile } from '../../sheet-watermark/sheet-watermark-raster'
import { decodeSheetImageSource, prepareSheetImageUrl } from '../../sheet-images/sheet-image-io'
import { sheetImageResourceFromDataUrl } from '../../sheet-images/sheet-image-source'
import { DOCUMENT_PHYSICAL_FRAME_LIMIT } from '../layout/document-frame-replay'
import { documentPrintSelectionPlan, isDocumentPrintSelectionLayout, projectDocumentPrintSelection } from './document-print-selection'
import { assertDocumentPermission, permissionTargetsForSelection } from '../permissions/document-permissions'
import { assertDocumentPrintPages, type DocumentPrintOutputAction } from './document-print-permissions'
import { assertDocumentPrintTask, DocumentPrintError, documentPrintPageRanges, normalizeDocumentPrintSettings, waitForDocumentPrint, yieldDocumentPrint, type DocumentPrintOptions, type DocumentPrintSettings } from './document-print-task'

export interface PreparedDocumentPrint {
  model: DocumentModel; layout: DocumentLayout; pages: LayoutPage[]; settings: DocumentPrintSettings
  /** Unfiltered geometry for author watermark anchors only. */
  watermarkLayout?: DocumentLayout
  readonly outputAction: DocumentPrintOutputAction
  images: Map<string, HTMLImageElement>; author: PreparedDocumentWatermarkRaster; instanceTile?: SheetWatermarkRasterTile
  residentBytes: number; options: DocumentPrintOptions; beginPrint(): void; dispose(): void
}
export function selectDocumentPrintPages(layout: DocumentLayout, settings: DocumentPrintSettings): LayoutPage[] {
  let pages: LayoutPage[]
  if (settings.scope === 'selection') {
    if (!isDocumentPrintSelectionLayout(layout)) throw new DocumentPrintError('DOC_PRINT_INVALID_SELECTION', '打印选区已失效。')
    const auxiliaryPages = new Set([...(layout.auxiliaryContent ?? []), ...(layout.noteDecorations ?? [])].map(item => item.page))
    pages = layout.pages.filter(page => {
      if (auxiliaryPages.has(page.index)) return true
      const content = layout.pageContent[page.index]
      return content && (content.lines.length || content.cells.length || content.images.length)
    })
    if (!pages.length) throw new DocumentPrintError('DOC_PRINT_EMPTY_SELECTION', '所选内容没有可打印的文字、单元格或图片。')
  } else if (settings.scope === 'custom') {
    const ranges = documentPrintPageRanges(settings.pageRanges, layout.pages.length)
    // Mark interval boundaries once. Overlap never expands into duplicate page arrays.
    const boundaries = new Int32Array(layout.pages.length + 1)
    for (const { start, end } of ranges) {
      boundaries[start - 1] = boundaries[start - 1]! + 1
      boundaries[end] = boundaries[end]! - 1
    }
    let active = 0
    pages = layout.pages.filter((_, index) => {
      active += boundaries[index]!
      return active > 0
    })
  } else {
    const start = settings.scope === 'all' ? 1 : settings.scope === 'current' ? settings.currentPage : settings.startPage
    const end = settings.scope === 'all' ? layout.pages.length : settings.scope === 'current' ? settings.currentPage : settings.endPage
    if (start > layout.pages.length || end > layout.pages.length) throw new DocumentPrintError('DOC_PRINT_PAGE_RANGE', '打印页码超出当前文档的物理页数。')
    pages = layout.pages.slice(start - 1, end)
  }
  if (!pages.length || pages.length * settings.copies > DOCUMENT_PHYSICAL_FRAME_LIMIT) throw new DocumentPrintError('DOC_PRINT_PAGE_LIMIT', '打印结果为空或超过40000页预算。')
  return settings.reverse ? pages.reverse() : pages
}
/** Keep the media request set aligned with the drawing visibility used by the page scene. */
export function documentPrintImageSources(model: DocumentModel, layout: DocumentLayout, pages: readonly LayoutPage[]): Set<string> {
  const properties = documentDrawingEffectiveProperties(model), selected = new Set(pages.map(page => page.index))
  const sources = new Set<string>()
  const collect = (images: DocumentLayout['images']) => {
    for (const image of images) if (selected.has(image.page) && properties.get('image:' + image.blockId)?.visible !== false) sources.add(image.src)
  }
  for (const page of pages) collect(layout.pageContent[page.index]!.images)
  for (const content of layout.auxiliaryContent ?? []) if (selected.has(content.page)) collect(content.images)
  for (const content of layout.noteDecorations ?? []) if (selected.has(content.page)) collect(content.images)
  return sources
}
export async function prepareDocumentPrint(input: DocumentModel, requested: DocumentPrintOptions = {},
  outputAction: DocumentPrintOutputAction = 'print'): Promise<PreparedDocumentPrint> {
  const controller = new AbortController(), deadline = requested.deadline ?? performance.now() + 60_000,
    chartThemes = requested.chartThemes, themeRevision = chartThemes?.revision.value ?? 0
  const externalAbort = () => controller.abort()
  requested.signal?.addEventListener('abort', externalAbort, { once: true })
  if (requested.signal?.aborted) controller.abort()
  const timer = setTimeout(() => controller.abort(), Math.max(0, deadline - performance.now()))
  let disposed = false, residentBytes = 0, author: PreparedDocumentWatermarkRaster | undefined, instanceTile: SheetWatermarkRasterTile | undefined
  const images = new Map<string, HTMLImageElement>()
  let fontsRegistry: DocumentFontRegistry | undefined
  const options: DocumentPrintOptions = { ...requested, chartThemes, deadline, signal: controller.signal,
    isCurrent: () => !disposed && !requested.signal?.aborted && requested.chartThemes === chartThemes
      && (chartThemes?.revision.value ?? 0) === themeRevision && (requested.isCurrent?.() ?? true) }
  const dispose = () => {
    if (disposed) return; disposed = true; controller.abort(); clearTimeout(timer); requested.signal?.removeEventListener('abort', externalAbort)
    for (const image of images.values()) image.src = ''; images.clear(); author?.dispose()
    fontsRegistry?.dispose(); fontsRegistry = undefined
    if (instanceTile) instanceTile.canvas.width = instanceTile.canvas.height = 1
  }
  try {
    assertDocumentPrintTask(options)
    const context = requested.permission ?? { documentId: input.id ?? '', userId: 'local-user' }
    assertDocumentPermission(input.permissionRules ?? [], context, outputAction)
    const settings = normalizeDocumentPrintSettings(requested.settings), model = cloneDocument(input)
    const selectionPlan = settings.scope === 'selection' ? documentPrintSelectionPlan(model, requested.selection, requested.selectionHost, settings.currentPage, requested.drawingSelection, requested.listSelectionRanges, requested.drawingInstances) : undefined
    if (selectionPlan && requested.listSelectionRanges) {
      const targets = requested.listSelectionRanges.flatMap(range => permissionTargetsForSelection(selectionPlan.model, range))
      assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
      assertDocumentPermission(model.permissionRules ?? [], context, outputAction, targets)
    }
    if (selectionPlan && requested.selection) assertDocumentPermission(model.permissionRules ?? [], context, 'view', permissionTargetsForSelection(selectionPlan.model, requested.selection))
    const host = requested.hostDocument ?? document
    fontsRegistry = new DocumentFontRegistry(host)
    const fonts = await fontsRegistry.prepare(model, { signal: options.signal, isCurrent: options.isCurrent, deadline, maximumBytes: options.maxWorkingBytes })
    residentBytes += fonts.fonts.reduce((sum, font) => sum + font.bytes.byteLength + font.asset.source.length * 2, 0)
    await prepareDocumentOutputFonts(model, { ...options, hostDocument: host, resolveFont: fonts.resolveFont, deadline,
      maxWorkingBytes: options.maxWorkingBytes ?? 256 * 1024 * 1024, onProgress: (done, total) => options.onProgress?.('fonts', done, total) })
    await yieldDocumentPrint(options)
    const fullLayout = await prepareDocumentTextLayout(model, createTextMeasurer(host, true), { documentId: model.id ?? 'docs-print', modelRevision: 0,
      computeClientFactory: options.computeClientFactory, mathWorkerFactory: options.mathWorkerFactory, paginationWorkerFactory: options.paginationWorkerFactory,
      signal: options.signal, deadline, isCurrent: options.isCurrent, fonts })
    const layout = selectionPlan ? projectDocumentPrintSelection(fullLayout, selectionPlan) : fullLayout
    const pages = selectDocumentPrintPages(layout, settings)
    options.onProgress?.('layout', layout.pages.length, layout.pages.length)
    assertDocumentPrintPages(model, layout, pages, context, outputAction); await yieldDocumentPrint(options)
    const maximum = options.maxWorkingBytes ?? 256 * 1024 * 1024
    const selectedIds = new Set(pages.flatMap(page => documentWatermarkRulesForPage(model, page, undefined, layout.pages).map(rule => rule.id)))
    const selectedAuthor = model.watermark ? { version: 1 as const, rules: model.watermark.rules.filter(rule => selectedIds.has(rule.id)) } : undefined
    author = await prepareDocumentWatermarkRaster({ ...model, watermark: selectedAuthor }, { ...options, signal: options.signal, deadline, isCurrent: options.isCurrent,
      maxWorkingBytes: maximum, user: requested.user })
    residentBytes += author.residentBytes
    if (requested.instanceWatermark) {
      const prepared = await prepareSheetWatermarkRasterTile(requested.instanceWatermark, { ...options, signal: options.signal, current: options.isCurrent,
        maxWorkingBytes: maximum - residentBytes, user: requested.user })
      instanceTile = prepared.tile; residentBytes += prepared.tile.canvas.width * prepared.tile.canvas.height * 4
    }
    const sources = documentPrintImageSources(model, layout, pages)
    let complete = 0
    for (const source of sources) {
      assertDocumentPrintTask(options)
      const resource = /^https?:\/\//i.test(source) ? await prepareSheetImageUrl(source, { signal: options.signal }) : sheetImageResourceFromDataUrl(source)
      const bytes = resource.width * resource.height * 4
      if (residentBytes + bytes > maximum) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '打印图片与水印超过工作内存预算。')
      const image = await waitForDocumentPrint(decodeSheetImageSource(resource.source, options.signal), options)
      images.set(source, image); residentBytes += bytes
      if (image.naturalWidth !== resource.width || image.naturalHeight !== resource.height) throw new DocumentPrintError('DOC_PRINT_IMAGE_DIMENSIONS', '打印图片实际解码尺寸与资源不一致。')
      options.onProgress?.('media', ++complete, sources.size); await yieldDocumentPrint(options)
    }
    assertDocumentPrintPages(model, layout, pages, context, outputAction); assertDocumentPrintTask(options)
    return { model, layout, ...(selectionPlan && selectedIds.size ? { watermarkLayout: fullLayout } : {}), pages, settings, outputAction, images, author, instanceTile, residentBytes, options,
      beginPrint() { assertDocumentPrintTask(options); clearTimeout(timer); delete options.deadline }, dispose }
  } catch (error) { dispose(); throw error }
}
