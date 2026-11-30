import type { DocumentMathVector } from './latex-mathjax-types'

/** The editor and print scene use the same retained equation geometry. Only
 * this individual formula is rasterized; the document remains a Canvas scene. */
export function paintDocumentMath(context: CanvasRenderingContext2D, vector: DocumentMathVector, color: string,
  x: number, baseline: number, size: number): void {
  const factor = size / 16
  context.save()
  try {
    context.translate(x, baseline); context.scale(factor, factor)
    for (const paint of vector.paints) {
      context.save()
      try {
        for (const clip of paint.clips) {
          const current = context.getTransform()
          context.transform(...clip.matrix); context.beginPath(); context.rect(clip.x, clip.y, clip.width, clip.height); context.clip(); context.setTransform(current)
        }
        context.transform(...paint.matrix)
        context.fillStyle = paint.fill === 'currentColor' ? color : paint.fill
        if (paint.kind === 'text') { context.font = paint.font; context.textBaseline = 'alphabetic'; context.fillText(paint.text, 0, 0) }
        else {
          const path = new Path2D(paint.path)
          if (paint.fill !== 'none') context.fill(path, 'nonzero')
          if (paint.stroke !== 'none') { context.strokeStyle = paint.stroke === 'currentColor' ? color : paint.stroke; context.lineWidth = paint.strokeWidth; context.lineCap = paint.linecap; context.lineJoin = paint.linejoin; context.stroke(path) }
        }
      } finally { context.restore() }
    }
  } finally { context.restore() }
}

export function createDocumentMathCanvas(vector: DocumentMathVector, fontSize: number, color: string,
  options: { host?: Document; ratio?: number; maximumBytes?: number } = {}): HTMLCanvasElement {
  const ratio = options.ratio ?? 1, width = Math.ceil(vector.width * fontSize / 16 * ratio), height = Math.ceil(vector.height * fontSize / 16 * ratio)
  if (!Number.isFinite(ratio) || ratio <= 0 || width > 16_384 || height > 16_384 || width * height * 4 > (options.maximumBytes ?? 64 * 1024 * 1024)) {
    throw new Error('DOC_MATH_RASTER_LIMIT: 公式纹理超过尺寸或内存预算。')
  }
  const canvas = (options.host ?? document).createElement('canvas'); canvas.width = Math.max(1, width); canvas.height = Math.max(1, height)
  const context = canvas.getContext('2d')
  if (!context) throw new Error('DOC_MATH_RASTER_PLATFORM: 无法创建公式 Canvas。')
  context.setTransform(ratio, 0, 0, ratio, 0, 0)
  paintDocumentMath(context, vector, color, 0, vector.baseline * fontSize / 16, fontSize)
  return canvas
}
