import type { LayoutPage } from '../layout/document-layout-types'
import type { RenderScene } from '../../../rendering/contracts'
import type { PreparedDocumentPrint } from './document-print-preparation'
import { sceneFromDocument } from '../rendering/document-scene'
import { paintSheetWatermarkViewport, type SheetWatermarkRasterTile } from '../../sheet-watermark/sheet-watermark-raster'
import { documentWatermarkRulesForPage } from '../watermark/document-watermark'
import { documentWatermarkPlacementDelta } from '../watermark/document-watermark-placement'
import { assertDocumentPrintTask, DocumentPrintError, waitForDocumentPrint } from './document-print-task'
import { DocumentShapeRasterOwner } from '../shapes/document-shape-raster'
import { DocumentChartRenderOwner } from '../charts/document-chart-render-owner'
import { documentLayoutShapes } from '../layout/document-shape-layout'
import { documentLayoutCharts } from '../layout/document-chart-layout'
import { documentDrawingEffectiveProperties } from '../shapes/document-drawing-state'
import { assertDocumentPrintPages } from './document-print-permissions'
import { prepareDocumentOutputFontSamples } from '../services/document-output-fonts'
import { DocumentGlyphRasterOwner } from '../rendering/document-glyph-raster'

/** Two versioned layer identities are reused across physical pages. */
export class DocumentPrintPageRasterOwner {
  private behind: HTMLCanvasElement; private front: HTMLCanvasElement; private scratch: HTMLCanvasElement; private version = 0
  private shapes?: DocumentShapeRasterOwner
  private charts?: DocumentChartRenderOwner
  private glyphs?: DocumentGlyphRasterOwner
  private prepared?: PreparedDocumentPrint
  private page?: number
  private disposed = false
  private readonly host: Document;
  constructor(host: Document = document) {
    this.host = host;

    this.behind = host.createElement('canvas'); this.front = host.createElement('canvas'); this.scratch = host.createElement('canvas')
  }
  /** Resources are prepared and released for one physical page at a time. */
  async preparePage(prepared: PreparedDocumentPrint, page: LayoutPage, maximumBytes: number): Promise<void> {
    this.clear()
    if (this.disposed) throw new DocumentPrintError('CANCELLED', '文档打印图形宿主已释放。')
    if (!Number.isSafeInteger(maximumBytes) || maximumBytes < 0) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '打印图形没有足够的工作内存。')
    const options = prepared.options, permission = options.permission ?? { documentId: prepared.model.id ?? '', userId: 'local-user' },
      viewport = { width: page.width, height: page.height, scrollLeft: page.x, scrollTop: page.y, zoom: 100 }, pages = new Set([page.index]),
      properties = documentDrawingEffectiveProperties(prepared.model),
      shapes = documentLayoutShapes(prepared.layout).filter(shape => shape.page === page.index && properties.get('shape:' + shape.shape.id)?.visible !== false)
    assertDocumentPrintPages(prepared.model, prepared.layout, [page], permission, prepared.outputAction)
    const owner = this.shapes = new DocumentShapeRasterOwner(() => {}, () => {}, maximumBytes)
    try {
      const shapeOptions = { computeClientFactory: options.computeClientFactory, pages, dpr: prepared.settings.dpr, hostDocument: this.host }
      owner.sync(prepared.model, prepared.layout, viewport, permission, shapeOptions)
      await waitForDocumentPrint(owner.ready(), options)
      assertDocumentPrintTask(options)
      owner.sync(prepared.model, prepared.layout, viewport, permission, shapeOptions)
      await waitForDocumentPrint(owner.ready(), options)
      if (shapes.some(shape => !owner.sources().has(shape.key))) throw new DocumentPrintError('DOC_PRINT_SHAPE_MISSING', '打印页面缺少完整形状场景。')
      const ids = new Set(documentLayoutCharts(prepared.layout).filter(chart => chart.page === page.index && properties.get('chart:' + chart.chart.id)?.visible !== false).map(chart => chart.chart.id)),
        remainingBytes = maximumBytes - owner.estimatedBytes
      if (ids.size) {
        if (remainingBytes <= 0) throw new DocumentPrintError('DOC_PRINT_MEMORY_LIMIT', '打印图表没有足够的工作内存。')
        const charts = this.charts = new DocumentChartRenderOwner(() => {}, () => {}, remainingBytes, options.computeClientFactory)
        charts.sync(prepared.model, (prepared.model.charts ?? []).filter(chart => ids.has(chart.id)), permission, options.chartThemes)
        await waitForDocumentPrint(charts.ready(), options)
        if ([...ids].some(id => !charts.sources().has(id))) throw new DocumentPrintError('DOC_PRINT_CHART_MISSING', '打印页面缺少完整图表场景。')
        const commands = charts.sources(), textSamples = function* () { for (const values of commands.values()) for (const command of values) if (command.kind === 'text') yield command }
        await prepareDocumentOutputFontSamples(textSamples(), {
          ...options, onProgress: undefined, deadline: options.deadline ?? performance.now() + 60_000, maxWorkingBytes: remainingBytes, hostDocument: this.host,
        })
      }
      assertDocumentPrintPages(prepared.model, prepared.layout, [page], permission, prepared.outputAction); assertDocumentPrintTask(options)
      if (this.disposed) throw new DocumentPrintError('CANCELLED', '文档打印图形宿主已释放。')
      this.prepared = prepared; this.page = page.index
      this.glyphs = new DocumentGlyphRasterOwner(this.host,
        Math.max(0, maximumBytes - owner.estimatedBytes - (this.charts?.estimatedBytes ?? 0)), prepared.settings.dpr)
    } catch (error) { this.clear(); throw error }
  }
  scene(prepared: PreparedDocumentPrint, page: LayoutPage): RenderScene {
    assertDocumentPrintTask(prepared.options)
    if (this.disposed || this.prepared !== prepared || this.page !== page.index) throw new DocumentPrintError('DOC_PRINT_PAGE_NOT_READY', '打印页面图形未完成准备。')
    const rules = documentWatermarkRulesForPage(prepared.model, page, undefined, prepared.layout.pages), layers = new Map<'behindText' | 'inFrontOfText', SheetWatermarkRasterTile[]>()
    for (const rule of rules) {
      const tile = prepared.author.tiles.get(rule.id)
      if (!tile) throw new DocumentPrintError('DOC_PRINT_WATERMARK_MISSING', '打印页面的作者水印未完成准备。')
      const delta = documentWatermarkPlacementDelta(prepared.model, rule, page, prepared.watermarkLayout ?? prepared.layout), list = layers.get(rule.layer) ?? []
      list.push(rule.placement ? { ...tile, offsetX: tile.offsetX + delta.x, offsetY: tile.offsetY + delta.y } : tile); layers.set(rule.layer, list)
    }
    if (prepared.instanceTile) { const list = layers.get('inFrontOfText') ?? []; list.push(prepared.instanceTile); layers.set('inFrontOfText', list) }
    const sources = new Map<number, Array<{ id: string; layer: 'behindText' | 'inFrontOfText'; source: HTMLCanvasElement; sourceVersion: number }>>()
    const images: Array<{ id: string; layer: 'behindText' | 'inFrontOfText'; source: HTMLCanvasElement; sourceVersion: number }> = []
    for (const [layer, tiles] of layers) {
      const canvas = layer === 'behindText' ? this.behind : this.front
      canvas.width = Math.ceil(page.width); canvas.height = Math.ceil(page.height)
      const context = canvas.getContext('2d')
      if (!context) throw new DocumentPrintError('DOC_PRINT_CANVAS', '无法绘制打印水印图层。')
      context.setTransform(canvas.width / page.width, 0, 0, canvas.height / page.height, 0, 0)
      for (const tile of tiles) {
        assertDocumentPrintTask(prepared.options); paintSheetWatermarkViewport(this.scratch, tile, page.width, page.height)
        context.drawImage(this.scratch, 0, 0, page.width, page.height)
      }
      images.push({ id: `print:${layer}`, layer, source: canvas, sourceVersion: ++this.version })
    }
    this.scratch.width = this.scratch.height = 1; sources.set(page.index, images)
    const point = { blockId: prepared.model.blocks[0]?.id ?? '', offset: 0 }
    const scene = sceneFromDocument(prepared.model, prepared.layout, { width: page.width, height: page.height, scrollLeft: page.x, scrollTop: page.y, zoom: 100 },
      { printing: true, selection: { anchor: point, focus: point }, focused: false, caretVisible: false, composing: false, images: prepared.images, authorWatermarks: sources,
        shapes: this.shapes?.sources(), charts: this.charts?.sources() ?? new Map(), glyphRaster: this.glyphs, permission: prepared.options.permission })
    return { ...scene, background: '#ffffff' }
  }
  get estimatedBytes(): number { return (this.shapes?.estimatedBytes ?? 0) + (this.charts?.estimatedBytes ?? 0) + (this.glyphs?.estimatedBytes ?? 0) }
  clear(): void {
    this.prepared = undefined; this.page = undefined; this.shapes?.dispose(); this.charts?.dispose(); this.shapes = undefined; this.charts = undefined
    this.glyphs?.dispose(); this.glyphs = undefined
    this.behind.width = this.behind.height = this.front.width = this.front.height = this.scratch.width = this.scratch.height = 1
  }
  dispose(): void { this.disposed = true; this.clear() }
}
