import type { LayoutPage } from '../layout/document-layout-types'
import type { RenderScene } from '../../../rendering/contracts'
import type { PreparedDocumentPrint } from './document-print-preparation'
import { sceneFromDocument } from '../rendering/document-scene'
import { paintSheetWatermarkViewport, type SheetWatermarkRasterTile } from '../../sheet-watermark/sheet-watermark-raster'
import { documentWatermarkRulesForPage } from '../watermark/document-watermark'
import { assertDocumentPrintTask, DocumentPrintError } from './document-print-task'

/** Two versioned layer identities are reused across physical pages. */
export class DocumentPrintPageRasterOwner {
  private behind: HTMLCanvasElement; private front: HTMLCanvasElement; private scratch: HTMLCanvasElement; private version = 0
  constructor(host: Document = document) {
    this.behind = host.createElement('canvas'); this.front = host.createElement('canvas'); this.scratch = host.createElement('canvas')
  }
  scene(prepared: PreparedDocumentPrint, page: LayoutPage): RenderScene {
    assertDocumentPrintTask(prepared.options)
    const rules = documentWatermarkRulesForPage(prepared.model, page), layers = new Map<'behindText' | 'inFrontOfText', SheetWatermarkRasterTile[]>()
    for (const rule of rules) {
      const tile = prepared.author.tiles.get(rule.id)
      if (!tile) throw new DocumentPrintError('DOC_PRINT_WATERMARK_MISSING', '打印页面的作者水印未完成准备。')
      const list = layers.get(rule.layer) ?? []; list.push(tile); layers.set(rule.layer, list)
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
      { printing: true, selection: { anchor: point, focus: point }, focused: false, caretVisible: false, composing: false, images: prepared.images, authorWatermarks: sources })
    return { ...scene, background: '#ffffff' }
  }
  clear(): void { this.behind.width = this.behind.height = this.front.width = this.front.height = this.scratch.width = this.scratch.height = 1 }
  dispose(): void { this.clear() }
}
