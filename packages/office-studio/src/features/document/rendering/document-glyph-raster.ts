import type { DocumentGlyphOutline } from '../layout/document-shaped-text'
import type { LayoutRect } from '../layout/document-layout-types'
import type { DocumentMathVector } from '../latex/latex-mathjax-types'
import { createDocumentMathCanvas } from '../latex/latex-math-raster'

interface GlyphTile { canvas: HTMLCanvasElement; bounds: LayoutRect; bytes: number; used: number }
/** A glyph atlas owner rasterizes retained Rust outlines, once per color/
 * scale. WebGPU composes these individual glyph textures in the shared scene. */
export class DocumentGlyphRasterOwner {
  private readonly outlines = new Map<DocumentGlyphOutline, Map<string, GlyphTile>>()
  private readonly equations = new Map<DocumentMathVector, Map<string, GlyphTile>>()
  private residentBytes = 0
  private generation = 0
  private disposed = false
  private readonly host: Document;
  private readonly maximumBytes: number;
  private readonly pixelRatio?: number;
  constructor(host: Document = document, maximumBytes = 64 * 1024 * 1024,
    pixelRatio?: number) {
    this.host = host; this.maximumBytes = maximumBytes; this.pixelRatio = pixelRatio;
    }
  beginFrame(): void { this.generation++ }
  get(outline: DocumentGlyphOutline, color: string, scale: number): GlyphTile | undefined {
    if (this.disposed) throw new Error('DOC_GLYPH_RASTER_DISPOSED: 字形栅格宿主已释放。')
    if (outline.start === outline.end || !outline.bounds.width || !outline.bounds.height) return undefined
    const dpr = Math.max(1, this.pixelRatio ?? this.host.defaultView?.devicePixelRatio ?? 1), ratio = Math.max(0.01, scale * dpr), key = `${color}\0${ratio}`,
      variants = this.outlines.get(outline) ?? new Map<string, GlyphTile>(), existing = variants.get(key)
    if (existing) { existing.used = this.generation; return existing }
    const padding = 2 / ratio, bounds = { x: outline.bounds.x - padding, y: outline.bounds.y - padding,
      width: outline.bounds.width + padding * 2, height: outline.bounds.height + padding * 2 },
      width = Math.ceil(bounds.width * ratio), height = Math.ceil(bounds.height * ratio), bytes = width * height * 4
    if (width > 16_384 || height > 16_384 || bytes > this.maximumBytes) throw new Error('DOC_GLYPH_RASTER_LIMIT: 字形纹理超过尺寸或内存预算。')
    this.evict(this.outlines, bytes); this.evict(this.equations, bytes)
    if (this.residentBytes + bytes > this.maximumBytes) throw new Error('DOC_GLYPH_RASTER_LIMIT: 当前可见字形超过纹理缓存预算。')
    const canvas = this.host.createElement('canvas'); canvas.width = width; canvas.height = height
    bounds.width = canvas.width / ratio; bounds.height = canvas.height / ratio
    const context = canvas.getContext('2d')
    if (!context) throw new Error('DOC_GLYPH_RASTER_PLATFORM: 无法创建真实字形 Canvas。')
    context.setTransform(ratio, 0, 0, ratio, -bounds.x * ratio, -bounds.y * ratio); context.fillStyle = color; context.beginPath()
    for (let index = outline.start; index < outline.end; index++) {
      const coordinate = index * 6, values = outline.coordinates
      switch (outline.commands[index]) {
        case 0: context.moveTo(values[coordinate]!, values[coordinate + 1]!); break
        case 1: context.lineTo(values[coordinate]!, values[coordinate + 1]!); break
        case 2: context.quadraticCurveTo(values[coordinate]!, values[coordinate + 1]!, values[coordinate + 2]!, values[coordinate + 3]!); break
        case 3: context.bezierCurveTo(values[coordinate]!, values[coordinate + 1]!, values[coordinate + 2]!, values[coordinate + 3]!, values[coordinate + 4]!, values[coordinate + 5]!); break
        case 4: context.closePath(); break
        default: throw new Error('DOC_GLYPH_RASTER_PROTOCOL: 字形轮廓命令无效。')
      }
    }
    context.fill('nonzero')
    const tile = { canvas, bounds, bytes, used: this.generation }; variants.set(key, tile); this.outlines.set(outline, variants); this.residentBytes += bytes
    return tile
  }
  /** One bounded owner accounts for shaped glyphs and equation textures. */
  getMath(vector: DocumentMathVector, fontSize: number, color: string, scale: number): GlyphTile {
    if (this.disposed) throw new Error('DOC_GLYPH_RASTER_DISPOSED: 公式栅格宿主已释放。')
    const dpr = Math.max(1, this.pixelRatio ?? this.host.defaultView?.devicePixelRatio ?? 1), ratio = Math.max(0.01, scale * dpr),
      key = `${fontSize}\0${color}\0${ratio}`, variants = this.equations.get(vector) ?? new Map<string, GlyphTile>(), existing = variants.get(key)
    if (existing) { existing.used = this.generation; return existing }
    const factor = fontSize / 16, width = Math.max(1, Math.ceil(vector.width * factor * ratio)), height = Math.max(1, Math.ceil(vector.height * factor * ratio)), bytes = width * height * 4
    this.evict(this.outlines, bytes); this.evict(this.equations, bytes)
    if (this.residentBytes + bytes > this.maximumBytes) throw new Error('DOC_MATH_RASTER_LIMIT: 当前可见公式超过纹理缓存预算。')
    const canvas = createDocumentMathCanvas(vector, fontSize, color, { host: this.host, ratio, maximumBytes: this.maximumBytes - this.residentBytes })
    const tile = { canvas, bounds: { x: 0, y: -vector.baseline * factor, width: canvas.width / ratio, height: canvas.height / ratio }, bytes, used: this.generation }
    variants.set(key, tile); this.equations.set(vector, variants); this.residentBytes += bytes
    return tile
  }
  private evict<K>(pool: Map<K, Map<string, GlyphTile>>, needed: number): void {
    for (const [source, entries] of pool) {
      if (this.residentBytes + needed <= this.maximumBytes) break
      for (const [entryKey, entry] of entries) if (entry.used !== this.generation) {
        entry.canvas.width = entry.canvas.height = 1; this.residentBytes -= entry.bytes; entries.delete(entryKey)
        if (this.residentBytes + needed <= this.maximumBytes) break
      }
      if (!entries.size) pool.delete(source)
    }
  }
  get estimatedBytes(): number { return this.residentBytes }
  dispose(): void {
    if (this.disposed) return
    this.disposed = true
    for (const pool of [this.outlines, this.equations]) { for (const variants of pool.values()) for (const tile of variants.values()) tile.canvas.width = tile.canvas.height = 1; pool.clear() }
    this.residentBytes = 0
  }
}
