import { PdfAnnotationType } from '../../features/pdf/pdf-kinds.ts'
import type { PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { DrawCommand, LineCommand } from '../../rendering/contracts.ts'
import { interactionTint } from '../../rendering/interaction-colors.ts'
import { annotationHex, pdfAnnotationStyle, pdfMarkerAnnotation, type PdfAnnotationStyle, type PdfMarkerKind } from './pdf-annotation-tools.ts'

export interface PdfPreviewPath {
  points: readonly PdfPoint[]
  width: number
  color: string
  cap: CanvasLineCap
  join: CanvasLineJoin
  miterLimit: number
  dash: number[]
  phase: number
  closed: boolean
}
export type PdfPreviewPathSink = (path: PdfPreviewPath) => void

/** The source pattern is never rewritten. Only a temporary preview that would
 * exceed the shared dash segment budget uses the equivalent average coverage. */
export function paintPdfPreviewPath(ctx: CanvasRenderingContext2D, path: PdfPreviewPath): void {
  const [first] = path.points
  if (!first || path.points.length < 2) return
  ctx.save()
  try {
    ctx.strokeStyle = path.color
    ctx.lineWidth = path.width
    ctx.lineCap = path.cap
    ctx.lineJoin = path.join
    ctx.miterLimit = path.miterLimit
    const pattern = path.dash.length % 2 ? [...path.dash, ...path.dash] : path.dash
    const period = pattern.reduce((value, segment) => value + segment, 0)
    let length = 0, last = first
    ctx.beginPath()
    ctx.moveTo(first[0], first[1])
    for (let i = 1; i < path.points.length; i++) {
      const point = path.points[i]!
      if (point[0] === last[0] && point[1] === last[1]) continue
      length += Math.hypot(point[0] - last[0], point[1] - last[1])
      ctx.lineTo(point[0], point[1])
      last = point
    }
    if (!length) return
    if (path.closed) { ctx.closePath(); length += Math.hypot(first[0] - last[0], first[1] - last[1]) }
    if (period > 0 && length / period * pattern.length / 2 > 100_000) {
      let coverage = 0
      for (let i = 0; i < pattern.length; i += 2) {
        coverage += pattern[i]! + (path.cap === 'butt' ? 0 : Math.min(path.width, pattern[i + 1]!))
      }
      ctx.globalAlpha *= Math.min(1, coverage / period)
      ctx.setLineDash([])
    } else {
      ctx.setLineDash(pattern)
      ctx.lineDashOffset = path.phase
    }
    ctx.stroke()
  } finally { ctx.restore() }
}

/** Use a bounded transparent texture for joined strokes. Both page backends
 * composite the same image. A new version invalidates the WebGPU image cache. */
export function createPdfPreviewLayer() {
  let canvas: HTMLCanvasElement | undefined, version = 0
  function clear() {
    if (canvas) canvas.width = canvas.height = 1
    canvas = undefined
  }
  function append(commands: DrawCommand[], paths: readonly PdfPreviewPath[], doc: Document, width: number, height: number) {
    if (!paths.length) { clear(); return }
    let left = width, top = height, right = 0, bottom = 0
    for (const path of paths) {
      const pad = path.width * (path.join === 'miter' ? path.miterLimit : 1) + 2
      for (const [x, y] of path.points) {
        left = Math.min(left, Math.floor(x - pad)); top = Math.min(top, Math.floor(y - pad))
        right = Math.max(right, Math.ceil(x + pad)); bottom = Math.max(bottom, Math.ceil(y + pad))
      }
    }
    left = Math.max(0, left); top = Math.max(0, top)
    const w = Math.min(width, right) - left, h = Math.min(height, bottom) - top
    if (w <= 0 || h <= 0) { clear(); return }
    if (canvas?.ownerDocument !== doc) clear()
    canvas ??= doc.createElement('canvas')
    const scale = Math.min(1, 4096 / Math.max(w, h), Math.sqrt(4_000_000 / w / h))
    const cols = Math.max(1, Math.floor(w * scale)), rows = Math.max(1, Math.floor(h * scale))
    if (canvas.width !== cols) canvas.width = cols
    if (canvas.height !== rows) canvas.height = rows
    const context = canvas.getContext('2d')
    if (!context) throw new Error('无法绘制 PDF 批注预览。')
    context.setTransform(1, 0, 0, 1, 0, 0)
    context.clearRect(0, 0, cols, rows)
    context.scale(cols / w, rows / h); context.translate(-left, -top)
    for (const path of paths) paintPdfPreviewPath(context, path)
    commands.push({ kind: 'image', source: canvas, sourceVersion: ++version, x: left, y: top, width: w, height: h })
  }
  return { append, clear }
}

/** Share path-length phase across sampled pen segments, resetting only for a new stroke or text run. */
function appendStroke(commands: DrawCommand[], points: readonly PdfPoint[], style: PdfAnnotationStyle,
  width: number, height: number, scale: number, sink?: PdfPreviewPathSink, closed = false, displayedWidth?: number): void {
  const { paint } = style, pen = paint?.style
  const color = interactionTint(annotationHex(paint?.color ?? style.color), paint && !paint.inheritOpacity ? paint.style.opacity : style.opacity)
  const dash = pen?.dash.map(value => value * scale)
  const strokeWidth = displayedWidth ?? Math.max(.5, style.lineWidth * scale)
  if (sink) {
    if (points.length >= 2) sink({ points, width: strokeWidth, color, cap: pen?.lineCap ?? 'round', join: pen?.lineJoin ?? 'round',
      miterLimit: pen?.miterLimit ?? 10, dash: dash ?? [], phase: (pen?.dashPhase ?? 0) * scale, closed })
    return
  }
  if (closed && points.length) points = [...points, points[0]!]
  const line: Omit<LineCommand, 'x1' | 'x2' | 'y1' | 'y2'> = { kind: 'line', color,
    width: strokeWidth, lineCap: pen?.lineCap ?? 'round', clip: { x: 0, y: 0, width, height } }
  let offset = (pen?.dashPhase ?? 0) * scale
  for (let i = 1; i < points.length; i++) {
    const [x1, y1] = points[i - 1]!, [x2, y2] = points[i]!
    if (x1 === x2 && y1 === y2) continue
    commands.push({ ...line, x1, y1, x2, y2, ...(dash?.length ? { dash, dashOffset: offset } : {}) })
    if (dash?.length) offset += Math.hypot(x2 - x1, y2 - y1)
  }
}

export function appendPdfInkPreview(commands: DrawCommand[], points: readonly PdfPoint[], style: PdfAnnotationStyle,
  page: PdfPage, width: number, height: number, cssWidth?: number, sink?: PdfPreviewPathSink): void {
  const scale = width / (page.rotation % 180 === 0 ? page.width : page.height)
  const screenWidth = cssWidth && !style.paint && style.lineWidth === pdfAnnotationStyle('ink').lineWidth ? 2 * width / cssWidth : undefined
  appendStroke(commands, points.map(([x, y]) => [x * width, y * height]), style, width, height, scale, sink, false, screenWidth)
}

/** Baselines follow the text's own bottom edge, including text on quarter-turned pages. */
export function appendPdfMarkerPreview(commands: DrawCommand[], kind: PdfMarkerKind, rectangles: readonly PdfRectangle[],
  style: PdfAnnotationStyle, page: PdfPage, width: number, height: number, cssWidth: number, sink?: PdfPreviewPathSink): void {
  const quads = pdfMarkerAnnotation(kind, rectangles, page.rotation)?.quads
  if (!quads) return
  const scale = width / (page.rotation % 180 === 0 ? page.width : page.height)
  const pixel = ([x, y]: PdfPoint): PdfPoint => [x * width, y * height]
  const mid = (a: PdfPoint, b: PdfPoint): PdfPoint => [(a[0] + b[0]) / 2, (a[1] + b[1]) / 2]
  for (const [tl, tr, bl, br] of quads) {
    if (kind === PdfAnnotationType.HIGHLIGHT) {
      const corners = [tl, tr, br, bl].map(pixel)
      commands.push({ kind: 'polygon', points: corners.map(([x, y]) => ({ x, y })),
        fill: interactionTint(annotationHex(style.color), style.opacity), clip: { x: 0, y: 0, width, height } })
      if (style.paint) appendStroke(commands, corners, style, width, height, scale, sink, true)
      continue
    }
    const start = pixel(kind === PdfAnnotationType.STRIKEOUT ? mid(tl, bl) : bl), end = pixel(kind === PdfAnnotationType.STRIKEOUT ? mid(tr, br) : br)
    if (kind !== PdfAnnotationType.SQUIGGLY) {
      appendStroke(commands, [start, end], style, width, height, scale, sink)
      continue
    }
    const dx = end[0] - start[0], dy = end[1] - start[1], length = Math.hypot(dx, dy)
    if (!length) continue
    const path: PdfPoint[] = [start], amplitude = 2 * width / cssWidth
    for (let step = 1; step <= 8; step++) {
      const displacement = (step % 2 ? amplitude : -amplitude) / length
      path.push([start[0] + dx * step / 8 - dy * displacement, start[1] + dy * step / 8 + dx * displacement])
    }
    appendStroke(commands, path, style, width, height, scale, sink)
  }
}
