import type { DocumentModel } from '../../domain/model.ts'
import type { SheetShapeText, SheetShapeFill, SheetShapeStroke } from '../../domain/sheet-shapes.ts'
import type { DrawingAffineMatrix } from '../../domain/drawing-affine.ts'
import { drawingAffinePoint } from '../../domain/drawing-affine.ts'
import { measureDocumentBlockCollections } from '../document/layout/document-block-measurement.ts'
import { measureDocumentTable } from '../document/layout/document-table-measurement.ts'
import { paragraphListMarkers } from '../document/model/document-lists.ts'
import type { LayoutMeasurer, LayoutLine } from '../document/layout/document-layout-types.ts'
import { documentBidiInvisible } from '../document/layout/document-bidi-line.ts'
import { sheetShapeTextBlocks } from './sheet-shape-text-model.ts'
import { SheetShapeError, normalizeSheetShapeData } from './sheet-shape-model.ts'
import { sheetShapeTextLeftToRightLines, sheetShapeTextVertical, sheetShapeTextWritingMatrix, sheetShapeTextWritingMeasurer } from './sheet-shape-text-writing.ts'
import { sheetShapeTextWarpMapping, sheetShapeTextWarpMesh, paintSheetShapeTextWarpMesh } from './sheet-shape-text-warp.ts'
import { applySheetShapeSurfaceEffects, sheetShapeSurfaceEffectBounds, type ShapeSurfaceBounds } from './sheet-shape-surface-effects.ts'
import { sheetShapeSceneProjection } from './sheet-shape-effects.ts'
import { applyDrawingMLEffectRaster, drawingMLEffectGraphForList, runRasterSteps, type DrawingMLRasterStep, type DrawingMLEffectRasterMetrics } from './drawingml-effect-raster'
import { drawingMLEffectSources } from './drawingml-effect-model'

export interface SheetShapeTextLayout {
  lines: LayoutLine[]; width: number; height: number; contentWidth: number; contentHeight: number; scale: number; offsetX: number; offsetY: number; rotation: number; document?: DocumentModel
  flowWidth: number; flowHeight: number; glyphTransforms: Map<LayoutLine['glyphs'][number], DrawingAffineMatrix>; sourceKey: string
}
interface TextRasterOptions { computeClientFactory?: import('./drawingml-effect-raster').DrawingMLEffectRasterOptions['computeClientFactory']; dpr?: number; maxWorkingBytes?: number; createCanvas?: () => HTMLCanvasElement; effectRotation?: number; prepared?: SheetShapeTextLayout; signal?: AbortSignal; onEffectsMetrics?: (metrics: DrawingMLEffectRasterMetrics) => void; configureStroke?: (context: CanvasRenderingContext2D, stroke: SheetShapeStroke, width: number, height: number) => void }
function sourceKey(text: SheetShapeText, width: number, height: number): string { return JSON.stringify([text, width, height]) }
/** Shared Docs block/text/table measurement. Writing directions adapt only
 * the local flow frame and inline advances; they never create another model. */
export function measureSheetShapeText(text: SheetShapeText, width: number, height: number, measurer: LayoutMeasurer): SheetShapeTextLayout {
  if (![width, height].every(value => Number.isFinite(value) && value > 0)) throw new SheetShapeError('SHEET_SHAPE_TEXT_RECT', '形状文字区域无效。')
  const padding = text.padding ?? { left: 4, top: 4, right: 4, bottom: 4 }, vertical = sheetShapeTextVertical(text.direction),
    innerWidth = Math.max(1, width - padding.left - padding.right), innerHeight = Math.max(1, height - padding.top - padding.bottom),
    flowWidth = vertical ? innerHeight : innerWidth, flowHeight = vertical ? innerWidth : innerHeight, writing = sheetShapeTextWritingMeasurer(text.direction, measurer),
    blocks = sheetShapeTextBlocks(text), measure = measureDocumentBlockCollections([blocks], { width: text.wrap === false ? 1e8 : flowWidth, markers: paragraphListMarkers(blocks), measurer: writing.measurer, measureTable: measureDocumentTable, maximumObjectHeight: flowHeight })
  const contentWidth = measure.lines.reduce((value, line) => Math.max(value, line.glyphs.reduce((end, glyph) => Math.max(end, glyph.x + glyph.width), line.x)), 0),
    authoredScale = (text.fontScale ?? 100000) / 100000, shrink = text.autoFit === 'shrink' ? Math.min(1, flowHeight / Math.max(1, measure.height), flowWidth / Math.max(1, contentWidth)) : 1, scale = authoredScale * shrink,
    offsetY = text.verticalAlign === 'middle' ? Math.max(0, (flowHeight - measure.height * scale) / 2) : text.verticalAlign === 'bottom' ? Math.max(0, flowHeight - measure.height * scale) : 0,
    offsetX = text.wrap === false && text.align === 'center' ? (flowWidth - contentWidth * scale) / 2 : text.wrap === false && text.align === 'right' ? flowWidth - contentWidth * scale : 0,
    glyphTransforms = new Map<LayoutLine['glyphs'][number], DrawingAffineMatrix>()
  if (sheetShapeTextLeftToRightLines(text.direction)) for (const line of measure.lines) {
    const delta = flowHeight / scale - 2 * line.y - line.height - 2 * offsetY / scale; line.y += delta; line.baseline += delta
    for (const glyph of line.glyphs) glyph.y += delta
  }
  for (const line of measure.lines) for (const glyph of line.glyphs) { const matrix = writing.glyphTransform(glyph, line); if (matrix) glyphTransforms.set(glyph, matrix) }
  return { lines: measure.lines, width, height, contentWidth, contentHeight: measure.height, scale, offsetX, offsetY, flowWidth, flowHeight, glyphTransforms,
    rotation: text.direction === 'vertical270' ? -Math.PI / 2 : vertical ? Math.PI / 2 : 0, document: text.document, sourceKey: sourceKey(text, width, height) }
}
function sourceBounds(text: SheetShapeText, layout: SheetShapeTextLayout): ShapeSurfaceBounds {
  let left = 0, top = 0, right = Math.max(1, layout.contentWidth), bottom = Math.max(1, layout.contentHeight)
  const extent = (text.runs?.reduce((max, run) => Math.max(max, run.stroke?.width ?? 0), text.stroke?.width ?? 0) ?? text.stroke?.width ?? 0) / 2
  for (const line of layout.lines) for (const glyph of line.glyphs) {
    const size = glyph.run.fontSize * 4 / 3, matrix = layout.glyphTransforms.get(glyph), bounds = { left: glyph.x - size / 2, top: line.baseline - size * 1.5,
      right: glyph.x + Math.max(glyph.width, size) + size / 2, bottom: line.baseline + size / 2 }
    for (const [x, y] of [[bounds.left, bounds.top], [bounds.right, bounds.top], [bounds.right, bounds.bottom], [bounds.left, bounds.bottom]]) {
      const point = matrix ? drawingAffinePoint(matrix, x!, y!) : { x: x!, y: y! }; left = Math.min(left, point.x - extent); top = Math.min(top, point.y - extent); right = Math.max(right, point.x + extent); bottom = Math.max(bottom, point.y + extent)
    }
  }
  return { left, top, right, bottom }
}
function textMesh(text: SheetShapeText, layout: SheetShapeTextLayout) {
  const warp = text.warp && text.warp.preset !== 'textNoShape' ? sheetShapeTextWarpMapping(text.warp, layout.flowWidth, layout.flowHeight) : undefined,
    mapping = { point: (x: number, y: number) => { x = x * layout.scale + layout.offsetX; y = y * layout.scale + layout.offsetY; return warp ? warp.point(x, y) : { x, y } } }
  return sheetShapeTextWarpMesh(mapping, sourceBounds(text, layout))
}
function paintedBounds(text: SheetShapeText, layout: SheetShapeTextLayout, rotation: number): ShapeSurfaceBounds {
  const bounds = textMesh(text, layout).bounds, scene = sheetShapeSceneProjection(layout.flowWidth, layout.flowHeight, text.effects),
    points = [[bounds.left, bounds.top], [bounds.right, bounds.top], [bounds.right, bounds.bottom], [bounds.left, bounds.bottom]].map(([x, y]) => drawingAffinePoint(scene.matrix, x!, y!))
  return sheetShapeSurfaceEffectBounds({ left: Math.min(...points.map(point => point.x)), top: Math.min(...points.map(point => point.y)),
    right: Math.max(...points.map(point => point.x)), bottom: Math.max(...points.map(point => point.y)) }, layout.flowWidth, layout.flowHeight, text.effects, rotation)
}
export function sheetShapeTextPaintBounds(text: SheetShapeText, layout: SheetShapeTextLayout, rotation = 0): ShapeSurfaceBounds {
  if (text.overflow !== 'overflow') return { left: 0, top: 0, right: layout.width, bottom: layout.height }
  const padding = text.padding ?? { left: 4, top: 4, right: 4, bottom: 4 }, matrix = sheetShapeTextWritingMatrix(text.direction, layout.width - padding.left - padding.right, layout.height - padding.top - padding.bottom),
    bounds = paintedBounds(text, layout, rotation + layout.rotation * 180 / Math.PI),
    points = [[bounds.left, bounds.top], [bounds.right, bounds.top], [bounds.right, bounds.bottom], [bounds.left, bounds.bottom]].map(([x, y]) => drawingAffinePoint(matrix, x!, y!))
  return { left: Math.min(0, ...points.map(point => point.x + padding.left)), top: Math.min(0, ...points.map(point => point.y + padding.top)),
    right: Math.max(layout.width, ...points.map(point => point.x + padding.left)), bottom: Math.max(layout.height, ...points.map(point => point.y + padding.top)) }
}
function canvas(bounds: ShapeSurfaceBounds, options: TextRasterOptions, remaining: number): { canvas: HTMLCanvasElement; bytes: number } {
  const ratio = options.dpr ?? 2, width = Math.ceil((bounds.right - bounds.left) * ratio), height = Math.ceil((bounds.bottom - bounds.top) * ratio), bytes = width * height * 4
  if (!Number.isFinite(ratio) || ratio < .25 || ratio > 4 || !Number.isSafeInteger(bytes) || bytes <= 0 || bytes > remaining || width > 16384 || height > 16384) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '形状文字位图超过内存或尺寸预算。')
  const result = (options.createCanvas ?? (() => document.createElement('canvas')))(); result.width = width; result.height = height; return { canvas: result, bytes }
}
export function drawSheetShapeText(context: CanvasRenderingContext2D, text: SheetShapeText, rect: { left: number; top: number; width: number; height: number },
  fill?: (context: CanvasRenderingContext2D, text: SheetShapeText, width: number, height: number) => string | CanvasGradient | CanvasPattern, options: TextRasterOptions = {}): SheetShapeTextLayout {
  return runRasterSteps(drawSheetShapeTextSteps(context, text, rect, fill, options))
}
export function* drawSheetShapeTextSteps(context: CanvasRenderingContext2D, text: SheetShapeText, rect: { left: number; top: number; width: number; height: number },
  fill?: (context: CanvasRenderingContext2D, text: SheetShapeText, width: number, height: number) => string | CanvasGradient | CanvasPattern, options: TextRasterOptions = {}): Generator<DrawingMLRasterStep, SheetShapeTextLayout, void> {
  const layout = options.prepared ?? measureSheetShapeText(text, rect.width, rect.height, { measure(content, font) { context.font = font; return context.measureText(content).width } })
  if (layout.sourceKey !== sourceKey(text, rect.width, rect.height)) throw new SheetShapeError('SHEET_SHAPE_TEXT_STALE', '形状文字布局与当前作者配置不匹配。')
  const draw = (target: CanvasRenderingContext2D) => {
    for (const line of layout.lines) {
      if (line.marker && line.markerStyle) { target.font = line.markerStyle.font; target.fillStyle = line.markerStyle.color ?? text.color ?? '#000000'; target.textBaseline = 'alphabetic'; target.fillText(line.marker, line.markerStyle.x, line.baseline) }
      for (const glyph of line.glyphs) {
        target.save()
        try {
          const rawFill = glyph.run.metadata?.shapeTextFill, runFill: SheetShapeFill | undefined = rawFill === undefined ? undefined : normalizeSheetShapeData({ version: 1, fill: rawFill }).fill
          const rawStroke = glyph.run.metadata?.shapeTextStroke
          const stroke = rawStroke === undefined ? text.stroke : normalizeSheetShapeData({ version: 1, stroke: rawStroke }).stroke
          const outline = stroke !== undefined && stroke.width > 0 && stroke.fill.kind !== 'none'
          if (outline) {
            if (options.configureStroke) options.configureStroke(target, stroke, layout.flowWidth, layout.flowHeight)
            else {
              target.lineWidth = stroke.width
              target.strokeStyle = fill ? fill(target, { ...text, fill: stroke.fill }, layout.flowWidth, layout.flowHeight) : stroke.fill.color ?? glyph.run.color
            }
          }
          target.font = glyph.font; target.textBaseline = 'alphabetic'; target.direction = glyph.direction ?? 'ltr'; target.textAlign = 'left'
          target.fillStyle = fill ? fill(target, { ...text, color: glyph.run.color, ...(runFill ? { fill: runFill } : {}) }, layout.flowWidth, layout.flowHeight) : glyph.run.color
          const matrix = layout.glyphTransforms.get(glyph); if (matrix) target.transform(matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f)
          if (glyph.run.highlight) { target.save(); target.fillStyle = glyph.run.highlight; target.fillRect(glyph.x, line.y, glyph.width, line.height); target.restore() }
          const size = glyph.run.fontSize * 4 / 3, baseline = line.baseline + (glyph.run.verticalAlign === 'superscript' ? -glyph.run.fontSize * .4 : glyph.run.verticalAlign === 'subscript' ? glyph.run.fontSize * .2 : 0)
          if (glyph.shaped && !glyph.shaped.native) for (const path of glyph.shaped.paths) {
            target.save(); target.translate(glyph.x + path.x, baseline + path.y); target.beginPath()
            for (let index = path.outline.start; index < path.outline.end; index++) {
              const at = index * 6, values = path.outline.coordinates
              switch (path.outline.commands[index]) {
                case 0: target.moveTo(values[at]!, values[at + 1]!); break
                case 1: target.lineTo(values[at]!, values[at + 1]!); break
                case 2: target.quadraticCurveTo(values[at]!, values[at + 1]!, values[at + 2]!, values[at + 3]!); break
                case 3: target.bezierCurveTo(values[at]!, values[at + 1]!, values[at + 2]!, values[at + 3]!, values[at + 4]!, values[at + 5]!); break
                case 4: target.closePath(); break
                default: throw new SheetShapeError('SHEET_SHAPE_GLYPH', '形状文字轮廓命令无效。')
              }
            }
            target.fill('nonzero')
            if (outline) target.stroke()
            target.restore()
          }
          else if (glyph.latex) { for (const primitive of glyph.latex.primitives) if (primitive.kind === 'text') { target.save(); target.font = primitive.font; target.fillText(primitive.text, glyph.x + primitive.x, baseline - glyph.latex.baseline + primitive.y); target.restore() } }
          else if (glyph.text !== '\t' && !documentBidiInvisible(glyph.displayText ?? glyph.text)) {
            const content = glyph.displayText ?? glyph.text
            target.fillText(content, glyph.x, baseline)
            if (outline) target.strokeText(content, glyph.x, baseline)
          }
          if (glyph.run.underline || glyph.run.strike) {
            target.strokeStyle = target.fillStyle; target.lineWidth = Math.max(.5, size / 16)
            for (const y of [glyph.run.underline ? baseline + size * .08 : undefined, glyph.run.strike ? baseline - size * .3 : undefined]) if (y !== undefined) { target.beginPath(); target.moveTo(glyph.x, y); target.lineTo(glyph.x + glyph.width, y); target.stroke() }
          }
        } finally { target.restore() }
      }
    }
  }
  const padding = text.padding ?? { left: 4, top: 4, right: 4, bottom: 4 }, matrix = sheetShapeTextWritingMatrix(text.direction, Math.max(1, rect.width - padding.left - padding.right), Math.max(1, rect.height - padding.top - padding.bottom))
  context.save()
  try {
    context.translate(rect.left, rect.top)
    if (text.overflow !== 'overflow') { context.beginPath(); context.rect(0, 0, rect.width, rect.height); context.clip() }
    context.translate(padding.left, padding.top); context.transform(matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f)
    if (!text.warp && !text.effects || text.warp?.preset === 'textNoShape' && !text.effects) { context.translate(layout.offsetX, layout.offsetY); context.scale(layout.scale, layout.scale); draw(context); return layout }
    const source = sourceBounds(text, layout), budget = options.maxWorkingBytes ?? 64 * 1024 * 1024, flat = canvas(source, options, budget)
    let output: ReturnType<typeof canvas> | undefined
    try {
      const flatContext = flat.canvas.getContext('2d'); if (!flatContext) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法创建形状文字源位图。')
      flatContext.setTransform(flat.canvas.width / (source.right - source.left), 0, 0, flat.canvas.height / (source.bottom - source.top), 0, 0); flatContext.translate(-source.left, -source.top); draw(flatContext)
      const rotation = (options.effectRotation ?? 0) + layout.rotation * 180 / Math.PI, bounds = paintedBounds(text, layout, rotation), mesh = textMesh(text, layout), scene = sheetShapeSceneProjection(layout.flowWidth, layout.flowHeight, text.effects)
      output = canvas(bounds, options, budget - flat.bytes)
      const target = output.canvas.getContext('2d'); if (!target) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法创建形状文字效果位图。')
      const ratioX = output.canvas.width / (bounds.right - bounds.left), ratioY = output.canvas.height / (bounds.bottom - bounds.top)
      target.setTransform(ratioX, 0, 0, ratioY, 0, 0); target.translate(-bounds.left, -bounds.top); target.transform(scene.matrix.a, scene.matrix.b, scene.matrix.c, scene.matrix.d, scene.matrix.e, scene.matrix.f)
      if (text.warp && text.warp.preset !== 'textNoShape') paintSheetShapeTextWarpMesh(target, flat.canvas, source, mesh, { x: 0, y: 0 })
      else { target.translate(layout.offsetX, layout.offsetY); target.scale(layout.scale, layout.scale); target.drawImage(flat.canvas, source.left, source.top, source.right - source.left, source.bottom - source.top) }
      flat.canvas.width = flat.canvas.height = 1
      applySheetShapeSurfaceEffects(output.canvas, { width: layout.flowWidth, height: layout.flowHeight, originX: bounds.left, originY: bounds.top, ratioX, ratioY,
        rotation, budget: budget - output.bytes, createCanvas: options.createCanvas }, text.effects)
      const graph = text.effects?.graph ?? (text.effects?.list?.length ? drawingMLEffectGraphForList(text.effects.list) : undefined)
      if (graph) {
        const source = output.canvas, empty = (options.createCanvas ?? (() => source.ownerDocument.createElement('canvas')))()
        empty.width = source.width; empty.height = source.height
        try {
          const sources = Object.fromEntries([...drawingMLEffectSources(graph)].map(name => [name, name === 'fill' || name === 'fillLine' ? source : empty]))
          yield () => applyDrawingMLEffectRaster(source, graph, { computeClientFactory: options.computeClientFactory, width: layout.flowWidth, height: layout.flowHeight, originX: bounds.left, originY: bounds.top, ratioX, ratioY,
            rotation, budget: budget - output!.bytes, createCanvas: options.createCanvas, signal: options.signal, sources, onMetrics: options.onEffectsMetrics,
            paintFill(target, value) { if (!fill) throw new Error('文字效果填充缺少宿主。'); target.fillStyle = fill(target, { ...text, fill: value }, layout.flowWidth, layout.flowHeight); target.fillRect(bounds.left, bounds.top, bounds.right - bounds.left, bounds.bottom - bounds.top) } })
        } finally { empty.width = empty.height = 1 }
      }
      context.drawImage(output.canvas, bounds.left, bounds.top, bounds.right - bounds.left, bounds.bottom - bounds.top)
    } finally { flat.canvas.width = flat.canvas.height = 1; if (output) output.canvas.width = output.canvas.height = 1 }
    return layout
  } finally { context.restore() }
}
