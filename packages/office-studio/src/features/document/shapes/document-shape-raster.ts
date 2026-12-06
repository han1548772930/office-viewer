import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout } from '../layout/document-layout-types'
import type { DocumentViewport } from '../rendering/document-scene'
import { documentLayoutShapes, type DocumentLayoutShape } from '../layout/document-shape-layout'
import { renderSheetShapeRaster, renderSheetShapeRasterAsync, type SheetShapeRaster, type SheetShapeRasterOptions } from '../../sheet-shapes/sheet-shape-renderer'
import { sheetShapeMediaKey, sheetShapePictureResources } from '../../sheet-shapes/sheet-shape-media'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { documentShapePermissionTargets } from './document-shape-permissions'
import { resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentDrawingEffectiveProperties } from './document-drawing-state'

export interface DocumentShapeRasterSource { shape: DocumentLayoutShape; raster: SheetShapeRaster; rank?: number }
export type DocumentShapeRasterSources = ReadonlyMap<string, DocumentShapeRasterSource>
export interface DocumentShapeRasterSyncOptions { pages?: ReadonlySet<number>; dpr?: number; hostDocument?: Document;
  computeClientFactory?: SheetShapeRasterOptions['computeClientFactory'] }
interface Entry extends DocumentShapeRasterSource { signature: string }
/** Host-local, bounded Canvas raster owner. Render backends consume the same
 * image commands; the author model and its geometry never become bitmaps. */
export class DocumentShapeRasterOwner {
  private entries = new Map<string, Entry>()
  private media = new Map<string, HTMLImageElement>()
  private mediaBytes = new Map<string, number>()
  private mediaErrors = new Map<string, string>()
  private rasterErrors = new Map<string, string>()
  private rasterPending = new Map<string, { signature: string; controller: AbortController; promise: Promise<void> }>()
  private rasterQueue = Promise.resolve()
  private pending = new Map<string, Promise<void>>()
  private finishMedia = new Map<string, () => void>()
  private generation = 0
  private version = 0
  private disposed = false
  private readonly changed: () => void;
  private readonly failed: (message: string) => void;
  private readonly maximumBytes: number;
  constructor(changed: () => void = () => {}, failed: (message: string) => void = () => {},
    maximumBytes = 96 * 1024 * 1024) {
    this.changed = changed; this.failed = failed; this.maximumBytes = maximumBytes;
    }
  sync(model: DocumentModel, layout: DocumentLayout, viewport: DocumentViewport, permission?: DocumentPermissionContext, options: DocumentShapeRasterSyncOptions = {}): void {
    if (this.disposed) return
    const scale = viewport.zoom / 100, dpr = options.dpr ?? Math.max(1, Math.min(2, (globalThis.devicePixelRatio ?? 1) * scale)), visiblePages = options.pages ?? new Set(layout.pages.filter(page => page.y * scale <= viewport.scrollTop + viewport.height + 64
      && (page.y + page.height) * scale >= viewport.scrollTop - 64).map(page => page.index))
    const properties = documentDrawingEffectiveProperties(model), all = documentLayoutShapes(layout).map(shape => properties.get('shape:' + shape.shape.id)?.selectable === false ? { ...shape, shape: { ...shape.shape, selectable: false } } : shape),
      visible = all.filter(shape => visiblePages.has(shape.page) && properties.get('shape:' + shape.shape.id)?.visible !== false
      && (!permission || resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', documentShapePermissionTargets(model, shape.shape.id)).allowed))
    const resources = sheetShapePictureResources(visible.map(item => item.shape)), resourceKeys = new Set(resources.map(sheetShapeMediaKey)), generation = this.generation
    for (const [key, image] of this.media) if (!resourceKeys.has(key)) {
      image.onload = image.onerror = null; image.src = ''; this.media.delete(key); this.mediaBytes.delete(key); this.finishMedia.get(key)?.()
    }
    for (const key of this.mediaErrors.keys()) if (!resourceKeys.has(key)) this.mediaErrors.delete(key)
    for (const resource of resources) {
      const key = sheetShapeMediaKey(resource)
      if (this.media.has(key) || this.mediaErrors.has(key)) continue
      const bytes = resource.width * resource.height * 4
      if (bytes + this.estimatedBytes > this.maximumBytes) this.invalidate()
      const reserved = this.estimatedBytes
      if (!Number.isSafeInteger(bytes) || bytes <= 0 || bytes + reserved > this.maximumBytes) {
        const message = '形状图片填充超过解码内存预算。'; this.mediaErrors.set(key, message); this.failed(message); continue
      }
      const image = options.hostDocument?.createElement('img') ?? new Image()
      this.media.set(key, image); this.mediaBytes.set(key, bytes)
      this.pending.set(key, new Promise<void>(resolve => { this.finishMedia.set(key, () => { this.pending.delete(key); this.finishMedia.delete(key); resolve() }) }))
      const finish = (message?: string) => {
        if (this.disposed || generation !== this.generation || this.media.get(key) !== image) return
        image.onload = image.onerror = null; this.finishMedia.get(key)?.()
        if (message) { this.mediaErrors.set(key, message); this.mediaBytes.delete(key); image.src = ''; this.failed(message) }
        this.invalidate(); this.changed()
      }
      image.onload = () => finish(image.naturalWidth === resource.width && image.naturalHeight === resource.height ? undefined : '形状图片填充的实际尺寸与作者资源不一致。')
      image.onerror = () => finish('形状图片填充加载失败。')
      image.src = resource.source
    }
    this.rasterErrors.clear()
    const retained = new Set<string>(); let bytes = [...this.mediaBytes.values()].reduce((sum, value) => sum + value, 0)
    for (const shape of visible) {
      const shapes = all.filter(other => other.page === shape.page && sameDocumentBlockHost(other.shape.placement.host, shape.shape.placement.host))
        .map(other => ({ ...other.shape, geometry: other.geometry }))
      const projected = { ...shape.shape, geometry: shape.geometry }
      const signature = JSON.stringify([projected, shapes.filter(item => shape.shape.shapeData?.connector && item.id !== projected.id), scale, dpr])
      const signatureBytes = signature.length * 2
      if (signatureBytes + bytes > this.maximumBytes) { const message = '形状作者场景超过缓存预算。'; this.rasterErrors.set(shape.key, message); this.failed(message); continue }
      // A replacement can use the synchronous renderer even when its previous
      // appearance required a Worker. Retire that job before either path can
      // publish, so its late pixels never replace the current author model.
      const obsolete = this.rasterPending.get(shape.key)
      if (obsolete && obsolete.signature !== signature) {
        obsolete.controller.abort(); this.rasterPending.delete(shape.key)
      }
      let entry = this.entries.get(shape.key)
      if (entry?.signature !== signature) { entry?.raster.dispose(); this.entries.delete(shape.key); entry = undefined }
      if (!entry) {
        const resources = sheetShapePictureResources([projected])
        if (resources.some(resource => this.pending.has(sheetShapeMediaKey(resource)) || this.mediaErrors.has(sheetShapeMediaKey(resource)))) continue
        const rasterOptions = { hostOffset: { x: 0, y: 0 }, dpr,
          maxWorkingBytes: Math.max(0, this.maximumBytes - this.estimatedBytes - signatureBytes), sourceVersion: ++this.version, connectors: { shapes },
          imageSource: (resource: Parameters<typeof sheetShapeMediaKey>[0]) => { const image = this.media.get(sheetShapeMediaKey(resource)); return image?.complete && image.naturalWidth ? image : undefined } }
        const waiting = this.rasterPending.get(shape.key)
        if (waiting?.signature === signature) { retained.add(shape.key); continue }
        try {
          const raster = renderSheetShapeRaster(projected, rasterOptions)
          entry = { shape, raster, signature, rank: properties.get('shape:'+shape.shape.id)?.rank }; this.entries.set(shape.key, entry)
        } catch (error) {
          if (!(error instanceof Error) || !error.message.startsWith('DRAWINGML_ASYNC_REQUIRED')) {
            const message = error instanceof Error ? error.message : String(error); this.rasterErrors.set(shape.key, message); this.failed(message); continue
          }
        }
        if (!entry) {
        const previous = this.rasterPending.get(shape.key)
        if (previous?.signature !== signature) {
          previous?.controller.abort()
          const controller = new AbortController()
          const pending = { signature, controller, promise: Promise.resolve() }
          const sourceVersion = ++this.version
          pending.promise = this.rasterQueue.then(async () => {
            if (controller.signal.aborted || this.disposed || generation !== this.generation) return
            const raster = await renderSheetShapeRasterAsync(projected, { computeClientFactory: options.computeClientFactory, hostOffset: { x: 0, y: 0 }, dpr, signal: controller.signal,
              maxWorkingBytes: Math.max(0, this.maximumBytes - this.estimatedBytes - signatureBytes), sourceVersion, connectors: { shapes },
              imageSource: resource => { const image = this.media.get(sheetShapeMediaKey(resource)); return image?.complete && image.naturalWidth ? image : undefined } })
            if (controller.signal.aborted || this.disposed || generation !== this.generation || this.rasterPending.get(shape.key) !== pending) { raster.dispose(); return }
            this.entries.get(shape.key)?.raster.dispose()
            this.entries.set(shape.key, { shape, raster, signature, rank: properties.get('shape:'+shape.shape.id)?.rank })
            this.rasterErrors.delete(shape.key); this.changed()
          }).catch(error => {
            if (controller.signal.aborted || this.disposed || generation !== this.generation) return
            const message = error instanceof Error ? error.message : String(error); this.rasterErrors.set(shape.key, message); this.failed(message)
          }).finally(() => { if (this.rasterPending.get(shape.key) === pending) this.rasterPending.delete(shape.key) })
          this.rasterPending.set(shape.key, pending); this.rasterQueue = pending.promise
        }
        retained.add(shape.key)
        continue
        }
      }
      bytes += entry.raster.bytes + signatureBytes
      if (bytes > this.maximumBytes) { entry.raster.dispose(); this.entries.delete(shape.key); const message = '可见形状绘制超出内存预算。'; this.rasterErrors.set(shape.key, message); this.failed(message); continue }
      entry.shape = shape; entry.rank=properties.get('shape:'+shape.shape.id)?.rank; retained.add(shape.key)
    }
    for (const [key, entry] of this.entries) if (!retained.has(key)) { entry.raster.dispose(); this.entries.delete(key) }
    for (const [key, pending] of this.rasterPending) if (!retained.has(key)) { pending.controller.abort(); this.rasterPending.delete(key) }
  }
  sources(): DocumentShapeRasterSources { return this.entries }
  get estimatedBytes(): number { return [...this.mediaBytes.values()].reduce((sum, value) => sum + value, 0) + [...this.entries.values()].reduce((sum, entry) => sum + entry.raster.bytes + entry.signature.length * 2, 0) }
  async ready(): Promise<void> {
    while (this.pending.size || this.rasterPending.size) await Promise.all([...this.pending.values(), ...[...this.rasterPending.values()].map(pending => pending.promise)])
    if (this.disposed) throw new Error('文档形状绘制已释放。')
    const message = this.mediaErrors.values().next().value ?? this.rasterErrors.values().next().value
    if (message) throw new Error(message)
  }
  private invalidate(): void { for (const pending of this.rasterPending.values()) pending.controller.abort(); this.rasterPending.clear(); for (const entry of this.entries.values()) entry.raster.dispose(); this.entries.clear() }
  clear(): void {
    this.generation++; this.invalidate()
    for (const image of this.media.values()) { image.onload = image.onerror = null; image.src = '' }
    for (const finish of [...this.finishMedia.values()]) finish()
    this.media.clear(); this.mediaBytes.clear(); this.mediaErrors.clear(); this.rasterErrors.clear()
  }
  dispose(): void { this.clear(); this.disposed = true }
}
