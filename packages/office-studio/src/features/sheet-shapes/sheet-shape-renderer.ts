import { sheetShapePathStroke, type ShapeRenderInput, type SheetShapeArrow, type SheetShapeData, type SheetShapeFill, type SheetShapeStroke } from '../../domain/sheet-shapes.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { sheetShapeCanvasPath, sheetShapeGeometry, type SheetShapeResolvedGeometry, type SheetShapeResolvedPath } from './sheet-shape-geometry.ts'
import { normalizeShapeRenderInput, SheetShapeError } from './sheet-shape-model.ts'
import { sheetShapeConnectorGeometry, type SheetShapeConnectorContext } from './sheet-shape-connectors.ts'
import { drawSheetShapeTextSteps, measureSheetShapeText, sheetShapeTextPaintBounds } from './sheet-shape-text-layout.ts'
import { DRAWING_AFFINE_IDENTITY, drawingAffinePoint } from '../../domain/drawing-affine.ts'
import { sheetSmartArtFrameGeometry, sheetSmartArtPresentationShapes } from './sheet-smart-art-presentation.ts'
import { sheetShapeSceneProjection } from './sheet-shape-effects.ts'
import { applySheetShapeSurfaceEffects, sheetShapeSurfaceEffectBounds, type ShapeSurfaceBounds } from './sheet-shape-surface-effects.ts'
import { applyDrawingMLEffectRaster, drawingMLEffectGraphForList, runRasterSteps, runRasterStepsAsync, type DrawingMLRasterStep, type DrawingMLEffectRasterMetrics } from './drawingml-effect-raster'
import { drawingMLEffectSources, drawingMLEffectFills } from './drawingml-effect-model'

export interface SheetShapeRasterOptions {
  computeClientFactory?: import('./drawingml-effect-raster').DrawingMLEffectRasterOptions['computeClientFactory']
  dpr?: number; maxWorkingBytes?: number; createCanvas?: () => HTMLCanvasElement
  imageSource?(resource: SheetImageResource): CanvasImageSource | undefined
  sourceVersion?: number; connectors?: SheetShapeConnectorContext; geometry?: SheetShapeResolvedGeometry; hostOffset?: { x: number; y: number }
  paintContent?(context: CanvasRenderingContext2D, rect: { left: number; top: number; width: number; height: number }, prepared: SheetShapeRasterOptions): void
  paintContentSteps?(context: CanvasRenderingContext2D, rect: { left: number; top: number; width: number; height: number }, prepared: SheetShapeRasterOptions): Generator<DrawingMLRasterStep, void, void>
  paintFills?: readonly SheetShapeFill[]
  contentBounds?: ShapeSurfaceBounds; clipContentToShape?: boolean
  /** Parent rotation for an independently rasterized content host. */
  effectRotation?: number
  signal?: AbortSignal
  /** Prepared bitmap effects are host-derived and never enter author data. */
  preparedPictures?: ReadonlyMap<string, CanvasImageSource>
  onEffectsMetrics?(metrics: DrawingMLEffectRasterMetrics): void
}
export interface SheetShapeRaster {
  canvas: HTMLCanvasElement; command: DrawCommand; bytes: number; geometry?: SheetShapeResolvedGeometry
  /** Borrowed render paths in geometry order; released with this raster owner. */
  hitPaths?: readonly Path2D[]
  dispose(): void
}
const patterns = new Map<string, HTMLCanvasElement>()
function rgba(color: string, opacity: number): string {
  const match = /^#([a-f\d]{6})$/i.exec(color)
  return match ? `rgba(${parseInt(match[1]!.slice(0, 2), 16)},${parseInt(match[1]!.slice(2, 4), 16)},${parseInt(match[1]!.slice(4, 6), 16)},${Math.max(0, Math.min(1, opacity))})` : color
}
function tone(color: string, mode: SheetShapeResolvedPath['fill']): string {
  const fraction = mode === 'darken' ? -.4 : mode === 'darkenLess' ? -.2 : mode === 'lighten' ? .4 : mode === 'lightenLess' ? .2 : 0, match = /^#([a-f\d]{6})$/i.exec(color)
  if (!fraction || !match) return color
  return `#${[0, 2, 4].map(start => { const value = parseInt(match[1]!.slice(start, start + 2), 16); return Math.round(fraction > 0 ? value + (255 - value) * fraction : value * (1 + fraction)).toString(16).padStart(2, '0') }).join('')}`
}
function patternCanvas(preset: string, foreground: string, background: string): HTMLCanvasElement {
  const key = `${preset}\0${foreground}\0${background}`, previous = patterns.get(key)
  if (previous) return previous
  const canvas = document.createElement('canvas'); canvas.width = canvas.height = 12
  const context = canvas.getContext('2d'); if (!context) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法绘制形状图案。')
  context.fillStyle = background; context.fillRect(0, 0, 12, 12); context.strokeStyle = foreground; context.fillStyle = foreground; context.lineWidth = /heavy|wide|dark/i.test(preset) ? 2 : 1
  const name = preset.toLowerCase()
  if (/pct\d+/.test(name)) {
    const percentage = Math.min(100, Number(name.slice(3))), grid = [[0, 8, 2, 10], [12, 4, 14, 6], [3, 11, 1, 9], [15, 7, 13, 5]]
    for (let row = 0; row < 4; row++) for (let col = 0; col < 4; col++) if (grid[row]![col]! < percentage / 100 * 16) context.fillRect(col * 3, row * 3, 3, 3)
  } else if (/dot|confetti|weave|divot|sphere/i.test(name)) { context.fillRect(2, 2, 2, 2); context.fillRect(8, 8, 2, 2) }
  else {
    context.beginPath()
    if (/horz|cross|grid|brick|plaid/i.test(name)) { context.moveTo(0, 3); context.lineTo(12, 3); context.moveTo(0, 9); context.lineTo(12, 9) }
    if (/vert|cross|grid|brick|plaid/i.test(name)) { context.moveTo(3, 0); context.lineTo(3, 12); context.moveTo(9, 0); context.lineTo(9, 12) }
    if (!/horz|vert|cross|grid|brick|plaid/i.test(name) || /diagcross/i.test(name)) for (let offset = -12; offset <= 12; offset += 6) {
      context.moveTo(offset, /down/i.test(name) ? 0 : 12); context.lineTo(offset + 12, /down/i.test(name) ? 12 : 0)
      if (/cross/i.test(name)) { context.moveTo(offset, 0); context.lineTo(offset + 12, 12) }
    }
    context.stroke()
  }
  if (patterns.size >= 128) { const [oldest, resource] = patterns.entries().next().value!; resource.width = resource.height = 1; patterns.delete(oldest) }
  patterns.set(key, canvas); return canvas
}
export function sheetShapeFillStyle(context: CanvasRenderingContext2D, fill: SheetShapeFill, width: number, height: number, options: SheetShapeRasterOptions = {}, mode: SheetShapeResolvedPath['fill'] = 'norm'): string | CanvasGradient | CanvasPattern {
  const color = tone(fill.color ?? '#156082', mode)
  if (fill.kind === 'none') return 'rgba(0,0,0,0)'
  if (fill.kind === 'solid') return rgba(color, fill.opacity ?? 1)
  if (fill.kind === 'pattern') { const pattern = fill.pattern!; return context.createPattern(patternCanvas(pattern.preset, pattern.foreground, pattern.background), 'repeat') ?? pattern.background }
  if (fill.kind === 'picture') {
    const source = options.preparedPictures?.get(JSON.stringify(fill.picture)) ?? options.imageSource?.(fill.picture!.resource)
    if (!source) throw new SheetShapeError('SHEET_SHAPE_MEDIA', '形状图片填充尚未完成准备。')
    const pattern = context.createPattern(source, fill.picture!.mode === 'tile' ? 'repeat' : 'no-repeat')
    if (!pattern) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法绘制形状图片填充。')
    const picture = fill.picture!, sourceWidth = picture.resource.width, sourceHeight = picture.resource.height, crop = picture.crop ?? { left: 0, top: 0, right: 0, bottom: 0 }, stretch = picture.stretch ?? { left: 0, top: 0, right: 0, bottom: 0 },
      sx = picture.mode === 'tile' ? picture.tile?.scaleX ?? 1 : width * (1 - stretch.left - stretch.right) / Math.max(1e-7, sourceWidth * (1 - crop.left - crop.right)),
      sy = picture.mode === 'tile' ? picture.tile?.scaleY ?? 1 : height * (1 - stretch.top - stretch.bottom) / Math.max(1e-7, sourceHeight * (1 - crop.top - crop.bottom))
    pattern.setTransform({ a: sx, d: sy, e: (picture.tile?.offsetX ?? width * stretch.left) - crop.left * sourceWidth * sx, f: (picture.tile?.offsetY ?? height * stretch.top) - crop.top * sourceHeight * sy })
    return pattern
  }
  const gradient = fill.gradient!, cx = width / 2, cy = height / 2
  let result: CanvasGradient
  if (gradient.kind === 'linear') { const angle = (gradient.angle ?? 0) * Math.PI / 180, extent = Math.abs(width * Math.cos(angle)) + Math.abs(height * Math.sin(angle)), dx = Math.cos(angle) * extent / 2, dy = Math.sin(angle) * extent / 2; result = context.createLinearGradient(cx - dx, cy - dy, cx + dx, cy + dy) }
  else if (gradient.kind === 'angular') result = context.createConicGradient((gradient.angle ?? 0) * Math.PI / 180, cx, cy)
  else { const focus = gradient.focus, x = focus ? width * ((focus.left ?? 0) + 1 - (focus.right ?? 0)) / 2 : cx, y = focus ? height * ((focus.top ?? 0) + 1 - (focus.bottom ?? 0)) / 2 : cy; result = context.createRadialGradient(x, y, 0, cx, cy, Math.max(width, height) / 2) }
  for (const stop of [...gradient.stops].sort((a, b) => a.position - b.position)) result.addColorStop(stop.position, rgba(tone(stop.color, mode), (stop.opacity ?? 1) * (fill.opacity ?? 1)))
  return result
}
export function configureSheetShapeStroke(context: CanvasRenderingContext2D, stroke: SheetShapeStroke, width: number, height: number, options: SheetShapeRasterOptions = {}, resolvedStyle?: CanvasRenderingContext2D['strokeStyle']): void {
  context.strokeStyle = resolvedStyle ?? sheetShapeFillStyle(context, stroke.fill, width, height, options); context.lineWidth = stroke.width
  context.lineJoin = stroke.join ?? 'miter'; context.lineCap = stroke.cap === 'flat' || !stroke.cap ? 'butt' : stroke.cap
  const dash: Record<NonNullable<SheetShapeStroke['dash']>, number[]> = { solid: [], roundDot: [1, 3], squareDot: [1, 3], dash: [4, 3], dashDot: [4, 3, 1, 3], longDash: [8, 3], longDashDot: [8, 3, 1, 3], longDashDotDot: [8, 3, 1, 3, 1, 3], systemDash: [3, 1], systemDashDot: [3, 1, 1, 1], systemDashDotDot: [3, 1, 1, 1, 1, 1] }
  if (stroke.dash === 'roundDot') context.lineCap = 'round'
  context.setLineDash(dash[stroke.dash ?? 'solid'].map(value => value * Math.max(1, stroke.width)))
}
function paintArrow(context: CanvasRenderingContext2D, arrow: SheetShapeArrow | undefined, point: { x: number; y: number }, angle: number, stroke: SheetShapeStroke, options: SheetShapeRasterOptions): void {
  if (!arrow || arrow.kind === 'none') return
  const size = { small: 2, medium: 3.5, large: 5 }, length = Math.max(5, stroke.width * size[arrow.length ?? 'medium']), halfWidth = Math.max(3, stroke.width * size[arrow.width ?? 'medium'] * .65)
  context.save(); context.translate(point.x, point.y); context.rotate(angle); context.fillStyle = sheetShapeFillStyle(context, stroke.fill, length, halfWidth * 2, options); context.strokeStyle = context.fillStyle; context.lineWidth = stroke.width; context.setLineDash([]); context.beginPath()
  if (arrow.kind === 'oval') context.ellipse(-length / 2, 0, length / 2, halfWidth, 0, 0, Math.PI * 2)
  else if (arrow.kind === 'diamond') { context.moveTo(0, 0); context.lineTo(-length / 2, -halfWidth); context.lineTo(-length, 0); context.lineTo(-length / 2, halfWidth); context.closePath() }
  else { context.moveTo(-length, -halfWidth); context.lineTo(0, 0); context.lineTo(-length, halfWidth); if (arrow.kind === 'stealth') context.lineTo(-length * .65, 0); if (arrow.kind !== 'open') context.closePath() }
  if (arrow.kind === 'open') context.stroke(); else context.fill()
  context.restore()
}
function endpoints(geometry: SheetShapeResolvedGeometry): { start: { x: number; y: number; angle: number }; end: { x: number; y: number; angle: number } } | undefined {
  const commands = geometry.paths.flatMap(path => path.commands), points: Array<{ x: number; y: number }> = []
  for (const command of commands) {
    if (command.kind === 'close') continue
    if (command.kind === 'arc') { points.push({ x: command.cx + command.rx * Math.cos(command.start), y: command.cy + command.ry * Math.sin(command.start) }, { x: command.cx + command.rx * Math.cos(command.end), y: command.cy + command.ry * Math.sin(command.end) }); continue }
    if (command.kind === 'cubic' || command.kind === 'quadratic') points.push({ x: command.x1, y: command.y1 })
    if (command.kind === 'cubic') points.push({ x: command.x2, y: command.y2 })
    points.push({ x: command.x, y: command.y })
  }
  const first = points[0], last = points.at(-1), next = first && points.find(point => Math.hypot(point.x - first.x, point.y - first.y) > 1e-8), previous = last && [...points].reverse().find(point => Math.hypot(point.x - last.x, point.y - last.y) > 1e-8)
  return first && last && next && previous ? { start: { ...first, angle: Math.atan2(first.y - next.y, first.x - next.x) }, end: { ...last, angle: Math.atan2(last.y - previous.y, last.x - previous.x) } } : undefined
}
function extraContentPoints(shape: ShapeRenderInput): Array<{ x: number; y: number }> {
  const data = shape.shapeData, result: Array<{ x: number; y: number }> = [], corners = (frame: ShapeRenderInput['geometry'], sx = 1, sy = 1, pad = 0) => { for (const [x, y] of [[-pad, -pad], [frame.width + pad, -pad], [frame.width + pad, frame.height + pad], [-pad, frame.height + pad]]) { const point = drawingAffinePoint(frame.matrix, x!, y!); result.push({ x: point.x * sx, y: point.y * sy }) } }
  if (data?.text?.geometry) corners(data.text.geometry)
  if (data?.smartArt) {
    const smart = data.smartArt, sx = shape.geometry.width / smart.viewport.width, sy = shape.geometry.height / smart.viewport.height
    for (const child of Object.values(smart.presentationShapes)) { const effect = child.data.effects, shadow = effect?.shadow, pad = Math.max((child.data.stroke?.width ?? 0) * 6, (shadow?.blur ?? 0) * 2 + Math.abs(shadow?.distance ?? 0), (effect?.glow?.radius ?? 0) * 2, effect?.softEdge ?? 0); corners(sheetSmartArtFrameGeometry(child.geometry), sx, sy, pad); if (child.textGeometry) corners(sheetSmartArtFrameGeometry(child.textGeometry), sx, sy) }
  }
  return result
}
export function renderSheetShapeRaster(raw: ShapeRenderInput, options: SheetShapeRasterOptions = {}): SheetShapeRaster {
  return runRasterSteps(renderSheetShapeRasterSteps(raw, options))
}
export function renderSheetShapeRasterAsync(raw: ShapeRenderInput, options: SheetShapeRasterOptions = {}): Promise<SheetShapeRaster> {
  return runRasterStepsAsync(renderSheetShapeRasterSteps(raw, options))
}
export function* renderSheetShapeRasterSteps(raw: ShapeRenderInput, options: SheetShapeRasterOptions = {}): Generator<DrawingMLRasterStep, SheetShapeRaster, void> {
  if (options.signal?.aborted) throw new DOMException('形状准备已取消。', 'AbortError')
  const shape = normalizeShapeRenderInput(raw), { width, height, matrix } = shape.geometry, data: SheetShapeData = shape.shapeData ?? { version: 1 }, stroke: SheetShapeStroke = data.stroke ?? { fill: { kind: 'solid', color: '#000000' }, width: 1 }, fill: SheetShapeFill = data.fill ?? { kind: 'solid', color: '#156082' },
    scene = sheetShapeSceneProjection(width, height, data.effects),
    geometry = options.geometry ?? (options.connectors ? sheetShapeConnectorGeometry(shape, options.connectors) : sheetShapeGeometry(shape)),
    points = geometry?.paths.flatMap(path => path.commands.flatMap(command => command.kind === 'close' ? [] : command.kind === 'arc' ? [{ x: command.cx - command.rx, y: command.cy - command.ry }, { x: command.cx + command.rx, y: command.cy + command.ry }] : [{ x: command.x, y: command.y }, ...(command.kind === 'cubic' || command.kind === 'quadratic' ? [{ x: command.x1, y: command.y1 }] : []), ...(command.kind === 'cubic' ? [{ x: command.x2, y: command.y2 }] : [])])) ?? [],
    textRect = data.text?.geometry ? { left: 0, top: 0, width: data.text.geometry.width, height: data.text.geometry.height } : geometry?.textRect ?? { left: 0, top: 0, width, height },
    textLayout = data.text?.text ? (() => {
      const measureCanvas = (options.createCanvas ?? (() => document.createElement('canvas')))(); measureCanvas.width = measureCanvas.height = 1
      try {
        const target = measureCanvas.getContext('2d'); if (!target) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法度量形状文字。')
        return measureSheetShapeText(data.text!, textRect.width, textRect.height, { measure(content, font) { target.font = font; return target.measureText(content).width } })
      } finally { measureCanvas.width = measureCanvas.height = 1 }
    })() : undefined,
    textBounds = textLayout && data.text ? sheetShapeTextPaintBounds(data.text, textLayout, options.effectRotation ?? Math.atan2(matrix.b, matrix.a) * 180 / Math.PI) : undefined,
    textPoints = textBounds ? [[textBounds.left, textBounds.top], [textBounds.right, textBounds.top], [textBounds.right, textBounds.bottom], [textBounds.left, textBounds.bottom]].map(([x, y]) => data.text?.geometry ? drawingAffinePoint(data.text.geometry.matrix, x!, y!) : { x: x! + textRect.left, y: y! + textRect.top }) : [],
    contentPoints = [...points, ...extraContentPoints(shape), ...textPoints, { x: 0, y: 0 }, { x: width, y: 0 }, { x: 0, y: height }, { x: width, y: height },
      ...(options.contentBounds ? [[options.contentBounds.left, options.contentBounds.top], [options.contentBounds.right, options.contentBounds.top], [options.contentBounds.right, options.contentBounds.bottom], [options.contentBounds.left, options.contentBounds.bottom]].map(([x, y]) => ({ x: x!, y: y! })) : [])],
    scenePoints = contentPoints.map(point => drawingAffinePoint(scene.matrix, point.x, point.y)),
    bounds = scenePoints.reduce((rect, point) => ({ left: Math.min(rect.left, point.x), top: Math.min(rect.top, point.y), right: Math.max(rect.right, point.x), bottom: Math.max(rect.bottom, point.y) }), { left: 0, top: 0, right: width, bottom: height }),
    effectRotation = options.effectRotation ?? Math.atan2(matrix.b, matrix.a) * 180 / Math.PI,
    paintedBounds = sheetShapeSurfaceEffectBounds(bounds, width, height, data.effects, effectRotation),
    maxStrokeWidth = data.stroke?.width ?? data.pathStrokes?.reduce((max, pathStroke) => Math.max(max, pathStroke.width), stroke.width) ?? stroke.width,
    pad = Math.ceil(maxStrokeWidth * 6) + 1,
    originX = paintedBounds.left - pad, originY = paintedBounds.top - pad, extentWidth = paintedBounds.right - paintedBounds.left + pad * 2, extentHeight = paintedBounds.bottom - paintedBounds.top + pad * 2,
    dpr = options.dpr ?? 2, pixelWidth = Math.ceil(extentWidth * dpr), pixelHeight = Math.ceil(extentHeight * dpr),
    // Native Path2D heap is opaque. Reserve an explicit conservative estimate
    // alongside pixels; this is not a measured browser allocation size.
    pathBytes = geometry?.paths.reduce((sum, path) => sum + 96 + path.commands.length * 128, 0) ?? 0,
    bytes = pixelWidth * pixelHeight * 4 + pathBytes
  if (!Number.isFinite(dpr) || dpr < .25 || dpr > 4 || pixelWidth > 16384 || pixelHeight > 16384 || !Number.isSafeInteger(bytes) || bytes > (options.maxWorkingBytes ?? 64 * 1024 * 1024)) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '形状Canvas超过内存或尺寸预算。')
  const canvas = (options.createCanvas ?? (() => document.createElement('canvas')))(); canvas.width = pixelWidth; canvas.height = pixelHeight
  const effectSources: Partial<Record<'fill' | 'line' | 'fillLine' | 'children', HTMLCanvasElement>> = {}
  const bitmapEffects: HTMLCanvasElement[] = [], preparedPictures = new Map(options.preparedPictures)
  let complete = false
  try {
    const fills = [data.fill, data.stroke?.fill, ...data.pathStrokes?.map(pathStroke => pathStroke.fill) ?? [],
      data.text?.fill, data.text?.stroke?.fill, ...data.text?.runs?.flatMap(run => [run.fill, run.stroke?.fill]) ?? [], ...options.paintFills ?? [],
      ...drawingMLEffectFills(data.effects?.graph), ...data.effects?.list?.flatMap(effect => drawingMLEffectFills(effect)) ?? [],
      ...drawingMLEffectFills(data.text?.effects?.graph)]
    for (const fill of fills) if (fill?.picture?.effects) {
      const picture = fill.picture, key = JSON.stringify(picture)
      if (preparedPictures.has(key)) continue
      const source = options.imageSource?.(picture.resource)
      if (!source) throw new SheetShapeError('SHEET_SHAPE_MEDIA', '图片效果来源尚未准备。')
      const pictureBytes = picture.resource.width * picture.resource.height * 4
      if (bytes + pictureBytes * 2 + bitmapEffects.reduce((sum, item) => sum + item.width * item.height * 4, 0) > (options.maxWorkingBytes ?? 64 * 1024 * 1024)) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '图片效果来源超过工作内存预算。')
      const bitmap = (options.createCanvas ?? (() => canvas.ownerDocument.createElement('canvas')))(); bitmap.width = picture.resource.width; bitmap.height = picture.resource.height
      bitmapEffects.push(bitmap)
      const target = bitmap.getContext('2d'); if (!target) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法准备图片效果。')
      target.drawImage(source, 0, 0, bitmap.width, bitmap.height)
      yield () => applyDrawingMLEffectRaster(bitmap, picture.effects!, { computeClientFactory: options.computeClientFactory, width: bitmap.width, height: bitmap.height, originX: 0, originY: 0, ratioX: 1, ratioY: 1,
        budget: (options.maxWorkingBytes ?? 64 * 1024 * 1024) - bytes - pictureBytes, createCanvas: options.createCanvas, signal: options.signal, onMetrics: options.onEffectsMetrics })
      preparedPictures.set(key, bitmap)
    }
    options = { ...options, preparedPictures }
    const context = canvas.getContext('2d'); if (!context) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法绘制形状。')
    context.setTransform(pixelWidth / extentWidth, 0, 0, pixelHeight / extentHeight, 0, 0); context.translate(-originX, -originY)
    context.transform(scene.matrix.a, scene.matrix.b, scene.matrix.c, scene.matrix.d, scene.matrix.e, scene.matrix.f)
    const paths = geometry ? geometry.paths.map((path, index) => ({
      ...path, path: sheetShapeCanvasPath(path.commands), paintStroke: sheetShapePathStroke(data, index) ?? stroke,
    })) : []
    const graph = data.effects?.graph ?? (data.effects?.list?.length ? drawingMLEffectGraphForList(data.effects.list) : undefined)
    for (const name of graph ? drawingMLEffectSources(graph) : []) {
      if ((Object.keys(effectSources).length + 2) * bytes + bitmapEffects.reduce((sum, item) => sum + item.width * item.height * 4, 0) > (options.maxWorkingBytes ?? 64 * 1024 * 1024)) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '效果来源超过聚合画布预算。')
      const layer = (options.createCanvas ?? (() => canvas.ownerDocument.createElement('canvas')))(); layer.width = pixelWidth; layer.height = pixelHeight
      effectSources[name] = layer
      const target = layer.getContext('2d'); if (!target) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法准备效果来源。')
      target.setTransform(context.getTransform())
      if (name === 'children') continue
      for (const path of paths) {
        if (name !== 'line' && path.fill !== 'none' && fill.kind !== 'none') { target.fillStyle = sheetShapeFillStyle(target, fill, width, height, options, path.fill); target.fill(path.path, path.fill === 'evenodd' ? 'evenodd' : 'nonzero') }
        if (name !== 'fill' && path.stroke && path.paintStroke.fill.kind !== 'none' && path.paintStroke.width > 0) { configureSheetShapeStroke(target, path.paintStroke, width, height, options); target.stroke(path.path) }
      }
    }
    for (const path of paths) {
      context.save()
      if (path.fill !== 'none' && fill.kind !== 'none') { context.fillStyle = sheetShapeFillStyle(context, fill, width, height, options, path.fill); context.fill(path.path, path.fill === 'evenodd' ? 'evenodd' : 'nonzero') }
      if (path.stroke && path.paintStroke.fill.kind !== 'none' && path.paintStroke.width > 0) { configureSheetShapeStroke(context, path.paintStroke, width, height, options); context.stroke(path.path) }
      context.restore()
    }
    const ends = geometry && endpoints(geometry)
    if (ends) for (const target of [context, effectSources.line?.getContext('2d'), effectSources.fillLine?.getContext('2d')]) if (target) {
      paintArrow(target, data.connector?.startArrow ?? stroke.startArrow, ends.start, ends.start.angle, stroke, options); paintArrow(target, data.connector?.endArrow ?? stroke.endArrow, ends.end, ends.end.angle, stroke, options)
    }
    context.setTransform(pixelWidth / extentWidth, 0, 0, pixelHeight / extentHeight, 0, 0); context.translate(-originX, -originY)
    context.transform(scene.matrix.a, scene.matrix.b, scene.matrix.c, scene.matrix.d, scene.matrix.e, scene.matrix.f)
    if (data.smartArt) {
      const smart = data.smartArt, sx = width / smart.viewport.width, sy = height / smart.viewport.height
      context.save(); context.scale(sx, sy)
      const projected = sheetSmartArtPresentationShapes({ ...shape, geometry: { width: smart.viewport.width, height: smart.viewport.height, matrix: { ...DRAWING_AFFINE_IDENTITY } } })
      for (const childShape of projected) {
        const local = childShape.geometry, raster = yield* renderSheetShapeRasterSteps(childShape, { ...options, paintContent: undefined, paintContentSteps: undefined, contentBounds: undefined, geometry: undefined, connectors: { shapes: projected }, maxWorkingBytes: (options.maxWorkingBytes ?? 64 * 1024 * 1024) - bytes })
        try {
          const command = raster.command; if (command.kind !== 'image') throw new SheetShapeError('SHEET_SHAPE_SMARTART', 'SmartArt子形状未生成图像。')
          context.save(); context.transform(local.matrix.a, local.matrix.b, local.matrix.c, local.matrix.d, local.matrix.e, local.matrix.f); context.drawImage(raster.canvas, command.x, command.y, command.width, command.height); context.restore()
          const children = effectSources.children?.getContext('2d')
          if (children) { children.save(); children.scale(sx, sy); children.transform(local.matrix.a, local.matrix.b, local.matrix.c, local.matrix.d, local.matrix.e, local.matrix.f); children.drawImage(raster.canvas, command.x, command.y, command.width, command.height); children.restore() }
        }
        finally { raster.dispose() }
      }
      context.restore()
    }
    if (data.text?.text) {
      const frame = data.text.geometry
      const textOptions = { ...options, prepared: textLayout, configureStroke: (target: CanvasRenderingContext2D, stroke: SheetShapeStroke, width: number, height: number) =>
        configureSheetShapeStroke(target, stroke, width, height, options) }
      context.save(); if (frame) context.transform(frame.matrix.a, frame.matrix.b, frame.matrix.c, frame.matrix.d, frame.matrix.e, frame.matrix.f)
      yield* drawSheetShapeTextSteps(context, data.text, textRect, (target, text, w, h) => text.fill ? sheetShapeFillStyle(target, text.fill, w, h, options) : text.color ?? '#000000',
        { ...textOptions, maxWorkingBytes: (options.maxWorkingBytes ?? 64 * 1024 * 1024) - bytes })
      context.restore()
      const children = effectSources.children?.getContext('2d')
      if (children) { children.save(); if (frame) children.transform(frame.matrix.a, frame.matrix.b, frame.matrix.c, frame.matrix.d, frame.matrix.e, frame.matrix.f)
        yield* drawSheetShapeTextSteps(children, data.text, textRect, (target, text, w, h) => text.fill ? sheetShapeFillStyle(target, text.fill, w, h, options) : text.color ?? '#000000', textOptions)
        children.restore() }
    }
    if (options.paintContent || options.paintContentSteps) {
      for (const target of [context, effectSources.children?.getContext('2d')]) if (target) {
      target.save()
      try {
        if (options.clipContentToShape && paths.length) {
          const clip = new Path2D(); for (const path of paths) clip.addPath(path.path)
          target.clip(clip, paths.some(path => path.fill === 'evenodd') ? 'evenodd' : 'nonzero')
        }
        const rect = geometry?.textRect ?? { left: 0, top: 0, width, height }
        if (options.paintContentSteps) yield* options.paintContentSteps(target, rect, options)
        else options.paintContent?.(target, rect, options)
      } finally { target.restore() }
      }
    }
    applySheetShapeSurfaceEffects(canvas, { width, height, originX, originY, ratioX: pixelWidth / extentWidth, ratioY: pixelHeight / extentHeight,
      rotation: effectRotation, createCanvas: options.createCanvas, budget: (options.maxWorkingBytes ?? 64 * 1024 * 1024) - bytes }, data.effects)
    if (graph) yield () => applyDrawingMLEffectRaster(canvas, graph, { computeClientFactory: options.computeClientFactory, width, height, originX, originY, ratioX: pixelWidth / extentWidth, ratioY: pixelHeight / extentHeight,
      rotation: effectRotation, createCanvas: options.createCanvas, budget: (options.maxWorkingBytes ?? 64 * 1024 * 1024) - bytes * (1 + Object.keys(effectSources).length) - bitmapEffects.reduce((sum, item) => sum + item.width * item.height * 4, 0),
      signal: options.signal, sources: effectSources, onMetrics: options.onEffectsMetrics, paintFill(target, fill) { target.fillStyle = sheetShapeFillStyle(target, fill, width, height, options); target.fillRect(originX, originY, extentWidth, extentHeight) } })
    if (options.signal?.aborted) throw new DOMException('形状准备已取消。', 'AbortError')
    complete = true
    const hitPaths = paths.map(path => path.path)
    return { canvas, bytes, geometry, hitPaths, command: { kind: 'image', source: canvas, sourceVersion: options.sourceVersion, x: originX, y: originY, width: extentWidth, height: extentHeight,
      matrix: { ...matrix, e: matrix.e + (options.hostOffset?.x ?? GRID_HEADER_WIDTH), f: matrix.f + (options.hostOffset?.y ?? GRID_HEADER_HEIGHT) }, drawingRef: { kind: 'shape', id: shape.id } }, dispose() { hitPaths.length = 0; canvas.width = canvas.height = 1 } }
  } catch (error) { canvas.width = canvas.height = 1; throw error }
  finally { if (!complete) canvas.width = canvas.height = 1; for (const source of [...Object.values(effectSources), ...bitmapEffects]) source.width = source.height = 1 }
}
/** Called when the last shape host shuts down; patterns hold no author data. */
export function releaseSheetShapePatterns(): void { for (const canvas of patterns.values()) canvas.width = canvas.height = 1; patterns.clear() }
