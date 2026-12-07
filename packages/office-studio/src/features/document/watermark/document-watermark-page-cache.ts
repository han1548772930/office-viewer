import type { DocumentModel } from '../../../domain/model'
import type { SheetWatermarkUser } from '../../../domain/sheet-watermark'
import type { DocumentWatermarkRule } from '../../../domain/document-watermark'
import type { DocumentLayout, LayoutPage } from '../layout/document-layout-types'
import type { DocumentPermissionContext } from '../permissions/document-permissions'
import type { DocumentViewport } from '../rendering/document-scene'
import { sceneOffset } from '../rendering/document-scene'
import { SheetWatermarkRenderCache } from '../../sheet-watermark/sheet-watermark-raster'
import { documentWatermarkRulesForPage } from './document-watermark'
import { documentWatermarkForPage } from './document-watermark-placement'
import type { DocumentTextWorkerFactories } from '../layout/document-text-preparation'

export interface DocumentPageWatermarkSource { id: string; layer: DocumentWatermarkRule['layer']; source: CanvasImageSource; sourceVersion: number }
export type DocumentPageWatermarkSources = ReadonlyMap<number, readonly DocumentPageWatermarkSource[]>
interface Plan { page: LayoutPage; rule: DocumentWatermarkRule; key: string }
interface Entry { cache: SheetWatermarkRenderCache; signature: string; error: string; width: number; height: number }
export const DOCUMENT_WATERMARK_MAX_PAGE_CACHES = 64
export const DOCUMENT_WATERMARK_MAX_VIEWPORT_PIXELS = 16_777_216

/** Visible page sizes own stable rasters; another paper size cannot mutate
 * a Canvas source already referenced by a command for the current frame. */
export class DocumentWatermarkPageCache {
  private entries = new Map<string, Entry>()
  private plans: Plan[] = []
  private disposed = false
  private changed: () => void;
  private failed: (message: string) => void;
  private readonly workers: DocumentTextWorkerFactories
  constructor(changed: () => void, failed: (message: string) => void, workers: DocumentTextWorkerFactories = {}) {
    this.workers = workers

    this.changed = changed; this.failed = failed;
  }
  sync(model: DocumentModel, layout: DocumentLayout, viewport: DocumentViewport, user: SheetWatermarkUser,
    permission?: DocumentPermissionContext, refreshModels = true): void {
    if (this.disposed) return
    if (layout.inspectionHost) { this.clear(); this.failed(''); return }
    const scale = viewport.zoom / 100, offset = sceneOffset(layout, viewport), plans: Plan[] = [], dimensions = new Map<string, LayoutPage>()
    for (const page of layout.pages) {
      const left = offset.x + page.x * scale, top = offset.y + page.y * scale
      if (left + page.width * scale < -20 || top + page.height * scale < -20 || left > viewport.width + 20 || top > viewport.height + 20) continue
      for (const rule of documentWatermarkRulesForPage(model, page, permission, layout.pages)) {
        const key = `${rule.id}/${page.width}/${page.height}${rule.placement ? '/' + page.index : ''}`
        plans.push({ page, rule, key }); dimensions.set(key, page)
      }
    }
    const pixels = [...dimensions.values()].reduce((sum, page) => sum + Math.ceil(page.width) * Math.ceil(page.height), 0)
    if (dimensions.size > DOCUMENT_WATERMARK_MAX_PAGE_CACHES || !Number.isFinite(pixels) || pixels > DOCUMENT_WATERMARK_MAX_VIEWPORT_PIXELS) {
      this.clear(); this.failed('DOCUMENT_WATERMARK_PAGE_BUDGET: 当前可见作者水印超过画布缓存预算。'); return
    }
    for (const [key, entry] of this.entries) if (!dimensions.has(key)) { entry.cache.dispose(); this.entries.delete(key) }
    this.plans = plans
    for (const [key, page] of dimensions) {
      let entry = this.entries.get(key), fresh = false
      if (!entry) {
        fresh = true
        const created: Entry = { cache: new SheetWatermarkRenderCache(this.changed, message => { created.error = message; this.failed(message) }, this.workers),
          signature: '', error: '', width: page.width, height: page.height }
        entry = created; this.entries.set(key, entry)
      }
      if (fresh || refreshModels || plans.some(plan => plan.key === key && plan.rule.placement)) {
        const rule = plans.find(plan => plan.key === key)!.rule, watermark = documentWatermarkForPage(model, rule, page, layout), signature = JSON.stringify([watermark, user])
        if (signature !== entry.signature) { entry.signature = signature; entry.error = ''; entry.cache.sync(watermark, user) }
      }
    }
    this.failed([...this.entries.values()].find(entry => entry.error)?.error ?? '')
    this.changed()
  }
  sources(): DocumentPageWatermarkSources {
    const result = new Map<number, DocumentPageWatermarkSource[]>()
    for (const { page, rule, key } of this.plans) {
      const entry = this.entries.get(key), source = entry?.cache.source(page.width, page.height)
      if (!source || !entry) continue
      const images = result.get(page.index) ?? []
      images.push({ id: rule.id, layer: rule.layer, source, sourceVersion: entry.cache.version }); result.set(page.index, images)
    }
    return result
  }
  clear(): void { for (const entry of this.entries.values()) entry.cache.dispose(); this.entries.clear(); this.plans = []; this.changed() }
  dispose(): void { this.disposed = true; this.clear() }
}
