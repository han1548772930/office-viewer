import type { DocumentShapedText } from './document-shaped-text'

/** Canvas exposes advances, but no source carets inside its native ligatures.
 * This non-editable measurement span asks the browser's own layout for Range
 * positions in the complete string; content is still painted on Canvas. */
export class DocumentNativeShaping {
  private readonly cache = new Map<string, DocumentShapedText>()
  private readonly span?: HTMLSpanElement
  private bytes = 0
  private disposed = false
  private readonly host: Document;
  private readonly context: CanvasRenderingContext2D | null;
  private readonly maximumBytes: number;
  constructor(host: Document, context: CanvasRenderingContext2D | null,
    maximumBytes = 16 * 1024 * 1024) {
    this.host = host; this.context = context; this.maximumBytes = maximumBytes;

    if (host.body) {
      const span = this.span = host.createElement('span')
      span.setAttribute('aria-hidden', 'true')
      Object.assign(span.style, { position: 'fixed', insetInlineStart: '-100000px', top: '0', width: 'max-content',
        whiteSpace: 'pre', visibility: 'hidden', pointerEvents: 'none', padding: '0', margin: '0', border: '0',
        fontKerning: 'normal', letterSpacing: '0', wordSpacing: '0', textTransform: 'none', unicodeBidi: 'bidi-override' })
    }
  }
  shape(text: string, font: string, direction: 'ltr' | 'rtl'): DocumentShapedText {
    if (this.disposed) throw new Error('DOC_NATIVE_SHAPING_DISPOSED: 浏览器字体度量宿主已释放。')
    const key = `${font}\0${direction}\0${text}`, cached = this.cache.get(key)
    if (cached) return cached
    const context = this.context
    if (context) { context.font = font; context.direction = direction; context.textAlign = 'left' }
    const metrics = context?.measureText(text), width = metrics?.width ?? text.length * 8,
      boundaries = [...new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(text)].map(part => part.index)
    boundaries.push(text.length)
    const carets: number[] = []
    const span = this.span
    try {
      if (span) {
        span.style.font = font; span.style.direction = direction; span.textContent = text; this.host.body.appendChild(span)
        const node = span.firstChild, box = span.getBoundingClientRect(), range = this.host.createRange(), ratio = box.width > 0 ? width / box.width : 1
        for (const offset of boundaries) {
          if (!offset) { carets.push(direction === 'rtl' ? width : 0); continue }
          if (!node) { carets.push(0); continue }
          range.setStart(node, offset); range.collapse(true)
          const rectangle = range.getClientRects()[0]
          if (rectangle && Number.isFinite(rectangle.left)) carets.push(Math.max(0, Math.min(width, (rectangle.left - box.left) * ratio)))
          else {
            // Engines without collapsed Range geometry still measure a prefix
            // within this unchanged fully shaped DOM text, not an isolated run.
            range.setStart(node, 0); range.setEnd(node, offset)
            const rectangles = [...range.getClientRects()], left = Math.min(...rectangles.map(rect => rect.left)), right = Math.max(...rectangles.map(rect => rect.right)),
              advance = rectangles.length ? Math.max(0, right - left) * ratio : 0
            carets.push(direction === 'rtl' ? width - advance : advance)
          }
        }
        range.detach()
      } else for (const offset of boundaries) {
        const advance = context?.measureText(text.slice(0, offset)).width ?? offset * 8
        carets.push(direction === 'rtl' ? width - advance : advance)
      }
    } finally { span?.remove(); if (span) span.textContent = '' }
    const clusters = boundaries.slice(0, -1).map((start, index) => {
      const end = boundaries[index + 1]!, clusterWidth = Math.max(0, Math.abs(carets[index + 1]! - carets[index]!))
      return { start, end, width: clusterWidth, paths: [], native: true,
        ascender: metrics?.fontBoundingBoxAscent ?? metrics?.actualBoundingBoxAscent ?? Number(/([\d.]+)px/u.exec(font)?.[1] ?? 16) * .82,
        descender: metrics?.fontBoundingBoxDescent ?? metrics?.actualBoundingBoxDescent ?? Number(/([\d.]+)px/u.exec(font)?.[1] ?? 16) * .18,
        carets: [{ offset: 0, x: direction === 'rtl' ? clusterWidth : 0 }, { offset: end - start, x: direction === 'rtl' ? 0 : clusterWidth }] }
    })
    const byteLength = text.length * 2 + clusters.length * 112, result: DocumentShapedText = { text, direction, width, clusters, byteLength }
    if (byteLength + key.length * 2 <= this.maximumBytes) {
      while (this.bytes + byteLength + key.length * 2 > this.maximumBytes && this.cache.size) {
        const [oldKey, old] = this.cache.entries().next().value!; this.bytes -= old.byteLength + oldKey.length * 2; this.cache.delete(oldKey)
      }
      this.cache.set(key, result); this.bytes += byteLength + key.length * 2
    }
    return result
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.span?.remove(); this.cache.clear(); this.bytes = 0 }
}
