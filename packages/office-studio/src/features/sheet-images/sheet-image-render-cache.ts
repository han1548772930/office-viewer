import type { SheetBackgroundImage, SheetImageResource } from '../../domain/sheet-images.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import { decodeSheetImageSource, readSheetImageResources, readSheetImageUrl, SheetImageLoadError } from './sheet-image-io.ts'

export interface SheetImageRenderStatus {
  readonly phase: 'queued' | 'loading' | 'ready' | 'error'
  readonly message?: string
  readonly formulaError?: '#CONNECT!' | '#VALUE!'
}
interface Entry {
  resource?: SheetImageResource; linked?: SheetBackgroundImage; controller: AbortController; source?: HTMLImageElement; bytes: number
  status: SheetImageRenderStatus; timedOut: boolean
}
/** Formula output has cell-local identity but a shared URL decode; authored media keeps its own identity. */
export const sheetImageRenderResourceKey = (resource: SheetImageResource): string => resource.metadata?.formulaLinkedImage === true
  ? `formula\0${resource.source}` : `${resource.id}\0${resource.source}`
const key = sheetImageRenderResourceKey
const backgroundId = (background: SheetBackgroundImage) => background.resource ? key(background.resource) : `linked\0${background.imageSourceType}\0${('source' in background ? background.source : '')}`
/** One editor owns all decodes and background rasterization; no decoded object enters the workbook. */
export class SheetImageRenderCache {
  private entries = new Map<string, Entry>()
  private running = new Set<Entry>()
  private disposed = false
  private background?: HTMLCanvasElement
  private backgroundKey = ''
  private backgroundGeneration = 0
  private changed: () => void;
  private failed: (message: string) => void;
  private maxBytes: number;
  private concurrency: number;
  private timeoutMs: number;
  constructor(changed: () => void, failed: (message: string) => void = () => {}, maxBytes = 64 * 1024 * 1024,
    concurrency = 2, timeoutMs = 20_000) {
    this.changed = changed; this.failed = failed; this.maxBytes = maxBytes; this.concurrency = concurrency; this.timeoutMs = timeoutMs;
    
    if (!Number.isSafeInteger(maxBytes) || maxBytes <= 0 || !Number.isSafeInteger(concurrency) || concurrency < 1 || concurrency > 8
      || !Number.isSafeInteger(timeoutMs) || timeoutMs <= 0) throw new RangeError('图片缓存预算、并发或超时参数无效。')
  }
  get(resource: SheetImageResource): CanvasImageSource | undefined { return this.entries.get(key(resource))?.source }
  /** Borrowed by the sheet gallery while the resource is in sync(). Only this cache clears src. */
  gallerySource(resource: SheetImageResource): HTMLImageElement | undefined {
    const entry = this.entries.get(key(resource))
    return entry?.status.phase === 'ready' ? entry.source : undefined
  }
  status(resource: SheetImageResource): SheetImageRenderStatus | undefined { return this.entries.get(key(resource))?.status }
  get errors(): readonly SheetImageRenderStatus[] { return [...this.entries.values()].filter(entry => entry.status.phase === 'error').map(entry => entry.status) }
  get residentBytes(): number { return [...this.entries.values()].reduce((sum, entry) => sum + entry.bytes, 0)
    + (this.background ? this.background.width * this.background.height * 4 : 0) }
  get backgroundVersion(): number { return this.backgroundGeneration }
  sync(resources: readonly SheetImageResource[], background?: SheetBackgroundImage | null): void {
    if (this.disposed) return
    const desired = new Map<string, { resource?: SheetImageResource; linked?: SheetBackgroundImage }>(resources.map(resource => [key(resource), { resource }]))
    if (background?.resource) desired.set(key(background.resource), { resource: background.resource })
    if (background && !background.resource) desired.set(backgroundId(background), { linked: background })
    for (const [id, entry] of this.entries) if (!desired.has(id)) { this.release(entry); this.entries.delete(id) }
    if (!background && this.background) { this.background.width = this.background.height = 1; this.background = undefined; this.backgroundKey = '' }
    for (const [id, request] of desired) {
      if (this.entries.has(id)) continue
      this.entries.set(id, { ...request, controller: new AbortController(), bytes: 0, status: { phase: 'queued' }, timedOut: false })
    }
    this.pump()
  }
  /** Retry is a derived resource operation and never changes the workbook or content history. */
  retry(resource?: SheetImageResource): void {
    if (this.disposed) return
    for (const [id, entry] of this.entries) {
      if (entry.status.phase !== 'error' || resource && id !== key(resource)) continue
      this.release(entry); this.entries.set(id, { resource: entry.resource, linked: entry.linked, controller: new AbortController(),
        timedOut: false, status: { phase: 'queued' }, bytes: 0 })
    }
    this.changed(); this.pump()
  }
  private pump(): void {
    if (this.disposed) return
    for (const [id, entry] of this.entries) {
      if (this.running.size >= this.concurrency) break
      if (entry.status.phase !== 'queued') continue
      this.running.add(entry); entry.status = { phase: 'loading' }
      void this.load(id, entry).finally(() => { this.running.delete(entry); this.pump() })
    }
  }
  private async load(id: string, entry: Entry): Promise<void> {
    const current = () => !this.disposed && this.entries.get(id) === entry && !entry.controller.signal.aborted
    const timer = globalThis.setTimeout(() => { entry.timedOut = true; entry.controller.abort() }, this.timeoutMs)
    let decoded: HTMLImageElement | undefined
    try {
      const linked = entry.linked
      if (!entry.resource && (!linked || linked.resource || linked.imageSourceType === 'UUID')) throw new TypeError('UUID 背景图需要绑定实际媒体资源后再显示。')
      const actual = entry.resource ? (await readSheetImageResources([entry.resource], { signal: entry.controller.signal, current }))[0]!
        : await readSheetImageUrl(('source' in linked! ? linked!.source : ''), { signal: entry.controller.signal, name: 'background', current })
      if (!current()) return
      // Reserve real encoded and decoded sizes before browser allocation. Placeholder dimensions do not reserve memory.
      const required = actual.width * actual.height * 4 + actual.source.length * 2
      if (this.residentBytes + required > this.maxBytes) throw new RangeError('可见图片解码超过缓存内存预算，请缩小显示区域。')
      entry.bytes = required
      decoded = await decodeSheetImageSource(actual.source, entry.controller.signal)
      if (!current()) return
      if (actual.mimeType !== 'image/svg+xml' && (decoded.naturalWidth !== actual.width || decoded.naturalHeight !== actual.height)) throw new TypeError('图片解码尺寸与编码内容不一致。')
      const requiredActual = decoded.naturalWidth * decoded.naturalHeight * 4 + actual.source.length * 2
      if (this.residentBytes - entry.bytes + requiredActual > this.maxBytes) throw new RangeError('图片实际解码尺寸超过缓存内存预算。')
      entry.bytes = requiredActual; entry.source = decoded; decoded = undefined
      entry.status = { phase: 'ready' }; this.backgroundKey = ''; this.changed()
    } catch (reason: unknown) {
      if (this.disposed || this.entries.get(id) !== entry || entry.controller.signal.aborted && !entry.timedOut) return
      const message = entry.timedOut ? '图片加载超时，请重试。' : reason instanceof Error ? reason.message : '图片显示失败。'
      entry.bytes = 0
      entry.status = { phase: 'error', message, formulaError: entry.timedOut || reason instanceof SheetImageLoadError && reason.code !== 'DECODE' ? '#CONNECT!' : '#VALUE!' }
      this.failed(message); this.changed()
    } finally { globalThis.clearTimeout(timer); if (decoded) decoded.src = '' }
  }
  /** A bounded Canvas pattern is composited by either backend; tiny tiles do not create millions of commands. */
  backgroundSource(geometry: SpreadsheetGeometry, viewport: GridViewport, config?: SheetBackgroundImage | null): HTMLCanvasElement | undefined {
    if (this.disposed || !config) { this.backgroundKey = ''; return undefined }
    const id = backgroundId(config), image = this.entries.get(id)?.source
    if (!image) return undefined
    const signature = `${id}\0${config.scaleX}/${config.scaleY}\0${JSON.stringify(viewport)}\0${geometry.frozenFirstRow}/${geometry.frozenFirstColumn}/${geometry.frozenRows}/${geometry.frozenColumns}\0${geometry.panes(viewport).map(pane => `${pane.clip.x},${pane.clip.y},${pane.clip.width},${pane.clip.height}`).join(';')}`
    if (this.background && signature === this.backgroundKey) return this.background
    const width = Math.max(1, Math.ceil(viewport.width)), height = Math.max(1, Math.ceil(viewport.height))
    const previousBytes = this.background ? this.background.width * this.background.height * 4 : 0
    if (this.residentBytes - previousBytes + width * height * 4 > this.maxBytes) { this.failed('背景图绘制区域超过内存预算。'); return undefined }
    const canvas = this.background ??= document.createElement('canvas')
    canvas.width = width; canvas.height = height
    const context = canvas.getContext('2d')
    if (!context) { this.failed('无法准备工作表背景图。'); return undefined }
    for (const pane of geometry.panes(viewport)) {
      if (!pane.clip.width || !pane.clip.height) continue
      const pattern = context.createPattern(image, 'repeat')
      if (!pattern) continue
      const frozenX = geometry.frozenColumns > 0 && pane.clip.x === geometry.headerWidth
      const frozenY = geometry.frozenRows > 0 && pane.clip.y === geometry.headerHeight
      pattern.setTransform({ a: config.scaleX * viewport.zoom, d: config.scaleY * viewport.zoom,
        e: geometry.headerWidth - geometry.sheetOriginX * viewport.zoom - (frozenX ? 0 : viewport.scrollLeft),
        f: geometry.headerHeight - geometry.sheetOriginY * viewport.zoom - (frozenY ? 0 : viewport.scrollTop) })
      context.fillStyle = pattern; context.fillRect(pane.clip.x, pane.clip.y, pane.clip.width, pane.clip.height)
    }
    this.backgroundKey = signature
    this.backgroundGeneration++
    return canvas
  }
  private release(entry: Entry): void { entry.controller.abort(); if (entry.source) entry.source.src = ''; entry.source = undefined; entry.bytes = 0 }
  clear(): void {
    this.entries.forEach(entry => this.release(entry)); this.entries.clear(); this.backgroundKey = ''
    if (this.background) { this.background.width = 1; this.background.height = 1; this.background = undefined }
  }
  dispose(): void { this.disposed = true; this.clear() }
}
