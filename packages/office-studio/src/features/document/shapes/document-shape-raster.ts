import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout } from '../layout/document-layout-types'
import type { DocumentViewport } from '../rendering/document-scene'
import { documentLayoutShapes, type DocumentLayoutShape } from '../layout/document-shape-layout'
import { renderSheetShapeRaster, type SheetShapeRaster } from '../../sheet-shapes/sheet-shape-renderer'
import { sheetShapeMediaKey, sheetShapePictureResources } from '../../sheet-shapes/sheet-shape-media'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { documentShapePermissionTargets } from './document-shape-permissions'
import { resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'

export interface DocumentShapeRasterSource { shape: DocumentLayoutShape; raster: SheetShapeRaster }
export type DocumentShapeRasterSources = ReadonlyMap<string, DocumentShapeRasterSource>
interface Entry extends DocumentShapeRasterSource { signature: string }
/** Host-local, bounded Canvas raster owner. Render backends consume the same
 * image commands; the author model and its geometry never become bitmaps. */
export class DocumentShapeRasterOwner {
  private entries = new Map<string, Entry>()
  private media = new Map<string, HTMLImageElement>()
  private pending = new Set<string>()
  private generation = 0
  private version = 0
  private disposed = false
  constructor(private readonly changed: () => void = () => {}, private readonly failed: (message: string) => void = () => {},
    private readonly maximumBytes = 96 * 1024 * 1024) {}
  sync(model: DocumentModel, layout: DocumentLayout, viewport: DocumentViewport, permission?: DocumentPermissionContext): void {
    if (this.disposed) return
    const scale = viewport.zoom / 100, visiblePages = new Set(layout.pages.filter(page => page.y * scale <= viewport.scrollTop + viewport.height + 64
      && (page.y + page.height) * scale >= viewport.scrollTop - 64).map(page => page.index))
    const all = documentLayoutShapes(layout), visible = all.filter(shape => visiblePages.has(shape.page)
      && (!permission || resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', documentShapePermissionTargets(model, shape.shape.id)).allowed))
    const resourceKeys = new Set<string>(), generation = this.generation
    for (const resource of sheetShapePictureResources(visible.map(item => item.shape))) {
      const key = sheetShapeMediaKey(resource); resourceKeys.add(key)
      if (this.media.has(key)) continue
      const image = new Image(); this.media.set(key, image); this.pending.add(key)
      image.onload = () => { if (!this.disposed && generation === this.generation && this.media.get(key) === image) { this.pending.delete(key); this.invalidate(); this.changed() } }
      image.onerror = () => { if (!this.disposed && generation === this.generation && this.media.get(key) === image) { this.pending.delete(key); this.failed('形状图片填充加载失败。'); this.changed() } }
      image.src = resource.source
    }
    for (const [key, image] of this.media) if (!resourceKeys.has(key)) { image.onload = image.onerror = null; image.src = ''; this.media.delete(key); this.pending.delete(key) }
    const retained = new Set<string>(); let bytes = 0
    for (const shape of visible) {
      const shapes = all.filter(other => other.page === shape.page && sameDocumentBlockHost(other.shape.placement.host, shape.shape.placement.host))
        .map(other => ({ ...other.shape, geometry: other.geometry }))
      const projected = { ...shape.shape, geometry: shape.geometry }
      const signature = JSON.stringify([projected, shapes.filter(item => shape.shape.shapeData?.connector && item.id !== projected.id), scale])
      let entry = this.entries.get(shape.key)
      if (entry?.signature !== signature) { entry?.raster.dispose(); this.entries.delete(shape.key); entry = undefined }
      if (!entry) {
        const resources = sheetShapePictureResources([projected])
        if (resources.some(resource => this.pending.has(sheetShapeMediaKey(resource)))) continue
        try {
          const raster = renderSheetShapeRaster(projected, { hostOffset: { x: 0, y: 0 }, dpr: Math.max(1, Math.min(2, (globalThis.devicePixelRatio ?? 1) * scale)),
            maxWorkingBytes: Math.max(0, this.maximumBytes - bytes), sourceVersion: ++this.version, connectors: { shapes },
            imageSource: resource => { const image = this.media.get(sheetShapeMediaKey(resource)); return image?.complete && image.naturalWidth ? image : undefined } })
          entry = { shape, raster, signature }; this.entries.set(shape.key, entry)
        } catch (error) { this.failed(error instanceof Error ? error.message : String(error)); continue }
      }
      bytes += entry.raster.bytes
      if (bytes > this.maximumBytes) { entry.raster.dispose(); this.entries.delete(shape.key); this.failed('可见形状绘制超出内存预算。'); continue }
      entry.shape = shape; retained.add(shape.key)
    }
    for (const [key, entry] of this.entries) if (!retained.has(key)) { entry.raster.dispose(); this.entries.delete(key) }
  }
  sources(): DocumentShapeRasterSources { return this.entries }
  private invalidate(): void { for (const entry of this.entries.values()) entry.raster.dispose(); this.entries.clear() }
  clear(): void {
    this.generation++; this.invalidate()
    for (const image of this.media.values()) { image.onload = image.onerror = null; image.src = '' }
    this.media.clear(); this.pending.clear()
  }
  dispose(): void { this.clear(); this.disposed = true }
}
