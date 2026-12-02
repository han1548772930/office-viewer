import type { SheetWatermarkRichText, SheetWatermarkTextRun } from '../../domain/sheet-watermark.ts'
import type { DrawingAffineMatrix } from '../../domain/drawing-affine.ts'
import type { LayoutGlyph } from '../document/layout/document-layout-types.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import type { SheetWatermarkRichTextLayout } from './sheet-watermark-rich-text-layout.ts'
import { normalizeSheetWatermarkRichText } from './sheet-watermark-rich-text-model.ts'
import { DocumentTextScenePainter } from '../document/rendering/document-text-scene.ts'
import { renderSheetShapeRasterSteps, sheetShapeFillStyle, configureSheetShapeStroke, type SheetShapeRasterOptions } from '../sheet-shapes/sheet-shape-renderer.ts'
import { runRasterSteps, type DrawingMLRasterStep } from '../sheet-shapes/drawingml-effect-raster'
import { sheetShapeSurfaceEffectBounds, type ShapeSurfaceBounds } from '../sheet-shapes/sheet-shape-surface-effects.ts'
import { sheetShapeSceneProjection } from '../sheet-shapes/sheet-shape-effects.ts'
import { sheetShapeTextWritingMatrix } from '../sheet-shapes/sheet-shape-text-writing.ts'
import { sheetShapeTextWarpMapping, sheetShapeTextWarpMesh, paintSheetShapeTextWarpMesh, type SheetShapeTextWarpMesh } from '../sheet-shapes/sheet-shape-text-warp.ts'
import { drawingAffinePoint } from '../../domain/drawing-affine.ts'

interface Outline { glyph: LayoutGlyph; baseline: number; color: string; transform?: DrawingAffineMatrix }
interface RunGroup {
  style?: SheetWatermarkTextRun; commands: DrawCommand[]; commandTransforms: Map<DrawCommand, DrawingAffineMatrix>; outlines: Outline[]
  bounds: ShapeSurfaceBounds; warp?: SheetShapeTextWarpMesh
}
function union(a: ShapeSurfaceBounds, b: ShapeSurfaceBounds): ShapeSurfaceBounds { return { left: Math.min(a.left, b.left), top: Math.min(a.top, b.top), right: Math.max(a.right, b.right), bottom: Math.max(a.bottom, b.bottom) } }
function transformed(bounds: ShapeSurfaceBounds, matrix: DrawingAffineMatrix): ShapeSurfaceBounds {
  const points = [[bounds.left, bounds.top], [bounds.right, bounds.top], [bounds.right, bounds.bottom], [bounds.left, bounds.bottom]].map(([x, y]) => drawingAffinePoint(matrix, x!, y!))
  return { left: Math.min(...points.map(point => point.x)), top: Math.min(...points.map(point => point.y)), right: Math.max(...points.map(point => point.x)), bottom: Math.max(...points.map(point => point.y)) }
}
function bodyMatrix(author: SheetWatermarkRichText, layout: SheetWatermarkRichTextLayout, shapeRotation: number): DrawingAffineMatrix {
  const base = sheetShapeTextWritingMatrix(author.direction, layout.innerWidth, layout.innerHeight),
    radians = ((author.rotation ?? 0) - (author.upright ? shapeRotation : 0)) % 360 * Math.PI / 180, cos = Math.cos(radians), sin = Math.sin(radians),
    cx = layout.innerWidth / 2, cy = layout.innerHeight / 2
  return { a: cos * base.a - sin * base.b, b: sin * base.a + cos * base.b, c: cos * base.c - sin * base.d, d: sin * base.c + cos * base.d,
    e: cx + cos * (base.e - cx) - sin * (base.f - cy), f: cy + sin * (base.e - cx) + cos * (base.f - cy) }
}
function groups(layout: SheetWatermarkRichTextLayout, author: SheetWatermarkRichText): RunGroup[] {
  const result = new Map<string, RunGroup>()
  const acquire = (id: string): RunGroup => {
    const style = layout.runStyles.get(id), owner = style?.paintGroup ?? id
    let group = result.get(owner)
    if (!group) { group = { style, commands: [], commandTransforms: new Map(), outlines: [], bounds: { left: Infinity, top: Infinity, right: -Infinity, bottom: -Infinity } }; result.set(owner, group) }
    return group
  }
  for (const line of layout.lines) {
    const painters = new Map<RunGroup, DocumentTextScenePainter>()
    for (const glyph of line.glyphs) {
      const group = acquire(glyph.run.id), color = layout.colors.get(glyph.run.id) ?? glyph.run.color, matrix = layout.glyphTransforms.get(glyph)
      let painter = painters.get(group)
      if (!painter) { painter = new DocumentTextScenePainter(group.commands, { x: value => value, y: value => value, scale: 1,
        clip: { x: 0, y: 0, width: layout.flowWidth, height: layout.flowHeight } }); painters.set(group, painter) }
      const baseline = line.baseline + (glyph.run.verticalAlign === 'superscript' ? -glyph.run.fontSize * .4 : glyph.run.verticalAlign === 'subscript' ? glyph.run.fontSize * .2 : 0),
        ink = glyph.run.fontSize * 4 / 3, pad = Math.max(1, (group.style?.paint?.stroke?.width ?? 0) / 2),
        bounds = { left: glyph.x - pad - (glyph.run.italic ? ink / 3 : 0), right: glyph.x + Math.max(glyph.width, ink) + pad + (glyph.run.italic ? ink / 3 : 0),
          top: baseline - Math.max(ink, glyph.shaped?.ascender ?? 0) - pad, bottom: baseline + Math.max(ink / 3, glyph.shaped?.descender ?? 0) + pad }
      group.bounds = union(group.bounds, matrix ? transformed(bounds, matrix) : bounds)
      if (glyph.shaped && !glyph.shaped.native) { painter.flush(); group.outlines.push({ glyph, baseline, color, ...(matrix ? { transform: matrix } : {}) }) }
      else if (matrix) {
        painter.flush(); const commands: DrawCommand[] = [], individual = new DocumentTextScenePainter(commands, { x: value => value, y: value => value, scale: 1,
          clip: { x: 0, y: 0, width: layout.flowWidth, height: layout.flowHeight } })
        individual.append(glyph, baseline, color); individual.flush()
        for (const command of commands) { group.commands.push(command); group.commandTransforms.set(command, matrix) }
      } else painter.append(glyph, baseline, color)
      for (const path of glyph.shaped?.paths ?? []) {
        const values = path.outline.coordinates
        for (let index = path.outline.start; index < path.outline.end; index++) {
          const count = path.outline.commands[index] === 3 ? 6 : path.outline.commands[index] === 2 ? 4 : path.outline.commands[index] === 4 ? 0 : 2
          for (let at = 0; at < count; at += 2) {
            let point = { x: glyph.x + path.x + values[index * 6 + at]!, y: baseline + path.y + values[index * 6 + at + 1]! }
            if (matrix) point = drawingAffinePoint(matrix, point.x, point.y)
            group.bounds = union(group.bounds, { left: point.x - pad, top: point.y - pad, right: point.x + pad, bottom: point.y + pad })
          }
        }
      }
      for (const y of [glyph.run.underline ? baseline + 2 : undefined, glyph.run.strike ? baseline - glyph.run.fontSize * .4 : undefined]) if (y !== undefined) {
        painter.flush(); const command: DrawCommand = { kind: 'line', x1: glyph.x, y1: y, x2: glyph.x + glyph.width, y2: y, color, width: 1 }
        group.commands.push(command); if (matrix) group.commandTransforms.set(command, matrix)
      }
    }
    for (const painter of painters.values()) painter.flush()
    const id = line.glyphs[0]?.run.id ?? '', group = acquire(id)
    for (const x of line.tabBars ?? []) { group.commands.push({ kind: 'line', x1: x, x2: x, y1: line.y, y2: line.y + line.height, color: layout.colors.get(id) ?? '#000000', width: 1 }); group.bounds = union(group.bounds, { left: x - 1, right: x + 1, top: line.y - 1, bottom: line.y + line.height + 1 }) }
  }
  const runs = [...result.values()].filter(group => Number.isFinite(group.bounds.left))
  if (author.warp && author.warp.preset !== 'textNoShape') {
    const mapping = sheetShapeTextWarpMapping(author.warp, layout.flowWidth, layout.flowHeight),
      sourceMapping = { point: (x: number, y: number) => mapping.point(x * layout.scaleX + layout.offsetX, y * layout.scaleY + layout.offsetY) }
    for (const group of runs) group.warp = sheetShapeTextWarpMesh(sourceMapping, group.bounds)
  }
  return runs
}
function effectBounds(group: RunGroup, rotation: number): ShapeSurfaceBounds {
  const bounds = group.warp?.bounds ?? group.bounds, width = Math.max(.01, bounds.right - bounds.left), height = Math.max(.01, bounds.bottom - bounds.top),
    projection = sheetShapeSceneProjection(width, height, group.style?.paint?.effects), points = [[0, 0], [width, 0], [width, height], [0, height]].map(([x, y]) => drawingAffinePoint(projection.matrix, x!, y!)),
    box = sheetShapeSurfaceEffectBounds({ left: Math.min(0, ...points.map(point => point.x)), top: Math.min(0, ...points.map(point => point.y)),
      right: Math.max(width, ...points.map(point => point.x)), bottom: Math.max(height, ...points.map(point => point.y)) }, width, height, group.style?.paint?.effects, rotation)
  return { left: bounds.left + box.left - 1, top: bounds.top + box.top - 1, right: bounds.left + box.right + 1, bottom: bounds.top + box.bottom + 1 }
}
function innerBounds(author: SheetWatermarkRichText, layout: SheetWatermarkRichTextLayout, shapeRotation: number, runs: RunGroup[]): ShapeSurfaceBounds {
  let flow = { left: 0, top: 0, right: layout.flowWidth, bottom: layout.flowHeight }
  const matrix = bodyMatrix(author, layout, shapeRotation), rotation = shapeRotation + Math.atan2(matrix.b, matrix.a) * 180 / Math.PI
  for (const group of runs) {
    const box = effectBounds(group, rotation)
    flow = union(flow, group.warp ? box : { left: box.left * layout.scaleX + layout.offsetX, right: box.right * layout.scaleX + layout.offsetX,
      top: box.top * layout.scaleY + layout.offsetY, bottom: box.bottom * layout.scaleY + layout.offsetY })
  }
  const result = transformed(flow, matrix)
  if (author.overflowX !== 'overflow') { result.left = 0; result.right = layout.innerWidth }
  if (author.overflowY !== 'overflow') { result.top = 0; result.bottom = layout.innerHeight }
  return result
}
export function sheetWatermarkRichTextBounds(author: SheetWatermarkRichText, layout: SheetWatermarkRichTextLayout, rotation = 0): ShapeSurfaceBounds {
  const bounds = innerBounds(author, layout, rotation, groups(layout, author)), x = -author.width / 2 + author.marginLeft, y = -author.height / 2 + author.marginTop
  return { left: bounds.left + x, top: bounds.top + y, right: bounds.right + x, bottom: bounds.bottom + y }
}
function outline(context: CanvasRenderingContext2D, entry: Outline, group: RunGroup, options: SheetShapeRasterOptions, strokeStyle?: CanvasRenderingContext2D['strokeStyle']): void {
  context.save()
  try {
    const matrix = entry.transform; if (matrix) context.transform(matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f)
    for (const path of entry.glyph.shaped?.paths ?? []) {
      const outline = path.outline; context.save()
      try {
        context.translate(entry.glyph.x + path.x, entry.baseline + path.y); context.beginPath()
        for (let index = outline.start; index < outline.end; index++) {
          const at = index * 6, values = outline.coordinates
          switch (outline.commands[index]) {
            case 0: context.moveTo(values[at]!, values[at + 1]!); break
            case 1: context.lineTo(values[at]!, values[at + 1]!); break
            case 2: context.quadraticCurveTo(values[at]!, values[at + 1]!, values[at + 2]!, values[at + 3]!); break
            case 3: context.bezierCurveTo(values[at]!, values[at + 1]!, values[at + 2]!, values[at + 3]!, values[at + 4]!, values[at + 5]!); break
            case 4: context.closePath(); break
            default: throw new Error('SHEET_WATERMARK_GLYPH_PROTOCOL: 字形轮廓命令无效。')
          }
        }
        if (!group.style?.paint?.fill) context.fillStyle = entry.color
        if (group.style?.paint?.fill?.kind !== 'none') context.fill('nonzero')
        if (group.style?.paint?.stroke?.width && group.style.paint.stroke.fill.kind !== 'none') { configureSheetShapeStroke(context, group.style.paint.stroke, group.bounds.right - group.bounds.left, group.bounds.bottom - group.bounds.top, options, strokeStyle); context.stroke() }
      } finally { context.restore() }
    }
  } finally { context.restore() }
}
/** A group's source bounds define its paint coordinates. Glyph-specific
 * translations/rotations restore cached gradient/picture stroke styles. */
function paintGroup(context: CanvasRenderingContext2D, group: RunGroup, options: SheetShapeRasterOptions): void {
  const paint = group.style?.paint, width = group.bounds.right - group.bounds.left, height = group.bounds.bottom - group.bounds.top,
    strokeStyle = paint?.stroke ? sheetShapeFillStyle(context, paint.stroke.fill, width, height, options) : undefined,
    fillStyle = paint?.fill ? sheetShapeFillStyle(context, paint.fill, width, height, options) : undefined
  if (paint) context.globalAlpha *= group.style?.opacity ?? 1
  context.translate(-group.bounds.left, -group.bounds.top)
  for (const command of group.commands) {
    context.save()
    try {
      const matrix = group.commandTransforms.get(command); if (matrix) context.transform(matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f)
      if (command.kind === 'text') {
        context.font = command.font; context.fillStyle = fillStyle ?? command.color; context.direction = command.direction ?? 'ltr'; context.textAlign = 'left'; context.textBaseline = 'alphabetic'
        if (paint?.fill?.kind !== 'none') { if (command.maxWidth === undefined) context.fillText(command.text, command.x, command.y); else context.fillText(command.text, command.x, command.y, command.maxWidth) }
        if (paint?.stroke?.width && paint.stroke.fill.kind !== 'none') { configureSheetShapeStroke(context, paint.stroke, width, height, options, strokeStyle); if (command.maxWidth === undefined) context.strokeText(command.text, command.x, command.y); else context.strokeText(command.text, command.x, command.y, command.maxWidth) }
      } else if (command.kind === 'line') { context.strokeStyle = fillStyle ?? command.color; context.lineWidth = command.width ?? 1; context.setLineDash([]); context.beginPath(); context.moveTo(command.x1, command.y1); context.lineTo(command.x2, command.y2); context.stroke() }
    } finally { context.restore() }
  }
  if (fillStyle) context.fillStyle = fillStyle
  for (const entry of group.outlines) outline(context, entry, group, options, strokeStyle)
}
function sourceCanvas(group: RunGroup, options: SheetShapeRasterOptions): { canvas: HTMLCanvasElement; bytes: number } {
  const ratio = Math.max(.25, options.dpr ?? 2), width = Math.ceil((group.bounds.right - group.bounds.left) * ratio), height = Math.ceil((group.bounds.bottom - group.bounds.top) * ratio), bytes = width * height * 4
  if (!Number.isSafeInteger(bytes) || bytes <= 0 || width > 16384 || height > 16384 || bytes >= (options.maxWorkingBytes ?? 64 * 1024 * 1024)) throw new RangeError('SHEET_WATERMARK_RASTER_LIMIT: 文字变形源位图超过内存或尺寸预算。')
  const canvas = (options.createCanvas ?? (() => document.createElement('canvas')))(); canvas.width = width; canvas.height = height
  try {
    const context = canvas.getContext('2d'); if (!context) throw new Error('SHEET_WATERMARK_CANVAS: 无法创建文字变形源位图。')
    context.setTransform(width / (group.bounds.right - group.bounds.left), 0, 0, height / (group.bounds.bottom - group.bounds.top), 0, 0); paintGroup(context, group, options)
    return { canvas, bytes }
  } catch (error) { canvas.width = canvas.height = 1; throw error }
}
/** One complete native run (including script font fragments) owns its alpha.
 * Warp transforms only the source fill/stroke; effects are generated after it. */
export function paintSheetWatermarkRichText(context: CanvasRenderingContext2D, author: SheetWatermarkRichText, layout: SheetWatermarkRichTextLayout, maxDraws: number, options: SheetShapeRasterOptions = {}): number {
  return runRasterSteps(paintSheetWatermarkRichTextSteps(context, author, layout, maxDraws, options))
}
export function* paintSheetWatermarkRichTextSteps(context: CanvasRenderingContext2D, author: SheetWatermarkRichText, layout: SheetWatermarkRichTextLayout, maxDraws: number, options: SheetShapeRasterOptions = {}): Generator<DrawingMLRasterStep, number, void> {
  if (JSON.stringify(normalizeSheetWatermarkRichText(author)) !== layout.sourceKey) throw new Error('SHEET_WATERMARK_STALE_TEXT_LAYOUT: 分段水印布局与当前作者配置不匹配。')
  if (!Number.isSafeInteger(maxDraws) || maxDraws < 0) throw new RangeError('SHEET_WATERMARK_RASTER_LIMIT: 分段水印绘制预算须为非负整数。')
  const runs = groups(layout, author), count = runs.reduce((count, group) => count + (group.warp?.draws ?? 0) + group.commands.reduce((total, command) => total + 1 + (command.kind === 'text' ? command.text.length : 0), 0)
    + group.outlines.reduce((total, entry) => total + (entry.glyph.shaped?.paths.reduce((paths, path) => paths + 1 + path.outline.end - path.outline.start, 0) ?? 0), 0), 0)
  if (!Number.isSafeInteger(count) || count > maxDraws) throw new RangeError('SHEET_WATERMARK_RASTER_LIMIT: 分段水印绘制超过累计预算。')
  const clip = innerBounds(author, layout, options.effectRotation ?? 0, runs), matrix = bodyMatrix(author, layout, options.effectRotation ?? 0),
    rotatedOptions = { ...options, effectRotation: (options.effectRotation ?? 0) + Math.atan2(matrix.b, matrix.a) * 180 / Math.PI }
  context.save()
  try {
    context.translate(-author.width / 2 + author.marginLeft, -author.height / 2 + author.marginTop)
    context.beginPath(); context.rect(clip.left, clip.top, clip.right - clip.left, clip.bottom - clip.top); context.clip()
    context.transform(matrix.a, matrix.b, matrix.c, matrix.d, matrix.e, matrix.f)
    if (!author.warp || author.warp.preset === 'textNoShape') { context.translate(layout.offsetX, layout.offsetY); context.scale(layout.scaleX, layout.scaleY) }
    for (const group of runs) {
      if (!group.style?.paint && !group.warp) { context.save(); try { context.translate(group.bounds.left, group.bounds.top); paintGroup(context, group, rotatedOptions) } finally { context.restore() }; continue }
      const bounds = group.warp?.bounds ?? group.bounds, width = bounds.right - bounds.left, height = bounds.bottom - bounds.top
      const raster = yield* renderSheetShapeRasterSteps({ id: 'watermark-run', source: { kind: 'preset', preset: 'none' },
          geometry: { width, height, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } },
          shapeData: { version: 1, fill: group.style?.paint?.fill ?? { kind: 'none' }, stroke: { width: 0, fill: { kind: 'none' } },
            ...(group.style?.paint?.effects ? { effects: group.style.paint.effects } : {}) } },
        { ...rotatedOptions, dpr: Math.max(.25, options.dpr ?? 2), maxWorkingBytes: options.maxWorkingBytes ?? 64 * 1024 * 1024,
          geometry: undefined, connectors: undefined, hostOffset: { x: 0, y: 0 }, contentBounds: { left: 0, top: 0, right: width, bottom: height }, clipContentToShape: false,
          paintFills: [group.style?.paint?.fill, group.style?.paint?.stroke?.fill].filter((fill): fill is NonNullable<typeof fill> => !!fill),
          paintContent: (target, _rect, prepared) => {
            if (!group.warp) { paintGroup(target, group, prepared); return }
            const source = sourceCanvas(group, { ...prepared, maxWorkingBytes: (prepared.maxWorkingBytes ?? 64 * 1024 * 1024) - target.canvas.width * target.canvas.height * 4 })
            try { paintSheetShapeTextWarpMesh(target, source.canvas, group.bounds, group.warp, { x: bounds.left, y: bounds.top }) }
            finally { source.canvas.width = source.canvas.height = 1 }
          } })
        try { const command = raster.command; if (command.kind !== 'image') throw new Error('SHEET_WATERMARK_CANVAS: 水印文字片段未生成图像。'); context.drawImage(raster.canvas, bounds.left + command.x, bounds.top + command.y, command.width, command.height) }
        finally { raster.dispose() }
    }
    return count
  } finally { context.restore() }
}
