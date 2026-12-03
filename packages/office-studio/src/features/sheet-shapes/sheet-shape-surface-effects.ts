import type { DrawingAffineMatrix } from '../../domain/drawing-affine.ts'
import type { SheetShapeEffects, SheetShapeEffectAlignment, SheetShapeShadow } from '../../domain/sheet-shapes.ts'
import { drawingAffinePoint, multiplyDrawingAffine } from '../../domain/drawing-affine.ts'
import { sheetShapeSceneProjection } from './sheet-shape-effects.ts'
import { sheetShapePresetShadows } from './sheet-shape-shadow-presets.ts'
import type { DrawingMLEffectGraph } from '../../domain/drawingml-effects'
import { compileDrawingMLEffectGraph, drawingMLEffectValue } from './drawingml-effect-model'

export interface ShapeSurfaceBounds { left: number; top: number; right: number; bottom: number }
export interface ShapeSurfaceOptions { width: number; height: number; originX: number; originY: number; ratioX: number; ratioY: number; budget: number; rotation?: number; createCanvas?: () => HTMLCanvasElement }
function alignment(value: SheetShapeEffectAlignment = 'b'): [number, number] {
  return [value === 'l' || value.endsWith('l') ? 0 : value === 'r' || value.endsWith('r') ? 1 : .5,
    value === 't' || value.startsWith('t') ? 0 : value === 'b' || value.startsWith('b') ? 1 : .5]
}
/** Alignment is the fixed point of the declared scale/skew, followed by the
 * polar displacement. Coordinates are local CSS pixels until rasterization. */
export function sheetShapeEffectMatrix(width: number, height: number, effect: Partial<Pick<SheetShapeShadow, 'scaleX' | 'scaleY' | 'skewX' | 'skewY' | 'alignment' | 'distance' | 'rotateWithShape'>> & { angle?: number; direction?: number }, rotation = 0): DrawingAffineMatrix {
  const [hx, hy] = alignment(effect.alignment), x = hx * width, y = hy * height, sx = effect.scaleX ?? 1, sy = effect.scaleY ?? 1,
    angle = (effect.angle ?? effect.direction ?? 0) * Math.PI / 180, a = sx, b = Math.tan((effect.skewY ?? 0) * Math.PI / 180) * sx,
    c = Math.tan((effect.skewX ?? 0) * Math.PI / 180) * sy, d = sy
  let linear = { a, b, c, d, e: Math.cos(angle) * (effect.distance ?? 0), f: Math.sin(angle) * (effect.distance ?? 0) }
  if (effect.rotateWithShape === false && rotation) {
    const radians = rotation * Math.PI / 180, cos = Math.cos(radians), sin = Math.sin(radians)
    linear = multiplyDrawingAffine({ a: cos, b: -sin, c: sin, d: cos, e: 0, f: 0 },
      multiplyDrawingAffine(linear, { a: cos, b: sin, c: -sin, d: cos, e: 0, f: 0 }))
  }
  const result = { ...linear, e: x - linear.a * x - linear.c * y + linear.e, f: y - linear.b * x - linear.d * y + linear.f }
  if (!Object.values(result).every(value => Number.isFinite(value) && Math.abs(value) <= 1e9)) throw new RangeError('形状效果变换超过可表示范围。')
  return result
}
function mapped(bounds: ShapeSurfaceBounds, matrix: DrawingAffineMatrix, pad = 0): ShapeSurfaceBounds {
  const points = [[bounds.left, bounds.top], [bounds.right, bounds.top], [bounds.right, bounds.bottom], [bounds.left, bounds.bottom]].map(([x, y]) => drawingAffinePoint(matrix, x!, y!))
  return { left: Math.min(...points.map(point => point.x)) - pad, top: Math.min(...points.map(point => point.y)) - pad,
    right: Math.max(...points.map(point => point.x)) + pad, bottom: Math.max(...points.map(point => point.y)) + pad }
}
export function sheetShapeSurfaceEffectBounds(bounds: ShapeSurfaceBounds, width: number, height: number, effects?: SheetShapeEffects, rotation = 0): ShapeSurfaceBounds {
  const values = [bounds], reflection = effects?.reflection
  for (const shadow of sheetShapePresetShadows(effects?.shadow)) if (shadow.kind !== 'inner') values.push(mapped(bounds, sheetShapeEffectMatrix(width, height, shadow, rotation), shadow.blur * 3))
  if (reflection) values.push(mapped(bounds, sheetShapeEffectMatrix(width, height, { ...reflection, scaleY: reflection.scaleY === undefined ? -.5 : -Math.abs(reflection.scaleY) }, rotation), (reflection.blur ?? 0) * 3))
  const depth = sheetShapeSceneProjection(width, height, effects).depth
  if (depth.x || depth.y) values.push({ left: bounds.left - depth.x, top: bounds.top - depth.y, right: bounds.right - depth.x, bottom: bounds.bottom - depth.y })
  const pad = Math.max((effects?.glow?.radius ?? 0) * 3, (effects?.softEdge ?? 0) * 3, effects?.shape3d?.contourWidth ?? 0)
  const simple = { left: Math.min(...values.map(value => value.left)) - pad, top: Math.min(...values.map(value => value.top)) - pad,
    right: Math.max(...values.map(value => value.right)) + pad, bottom: Math.max(...values.map(value => value.bottom)) + pad }
  const graph = effects?.graph ?? (effects?.list?.length ? { kind: 'cont' as const, attributes: { type: 'tree' }, children: effects.list } : undefined)
  return graph ? drawingMLEffectBounds(simple, width, height, graph, rotation) : simple
}
function drawingMLEffectBounds(owner: ShapeSurfaceBounds, width: number, height: number, graph: DrawingMLEffectGraph, rotation: number): ShapeSurfaceBounds {
  const plan = compileDrawingMLEffectGraph(graph), bounds = new Map<number, ShapeSurfaceBounds>()
  const union = (values: ShapeSurfaceBounds[]) => ({ left: Math.min(...values.map(value => value.left)), top: Math.min(...values.map(value => value.top)),
    right: Math.max(...values.map(value => value.right)), bottom: Math.max(...values.map(value => value.bottom)) })
  for (const id of plan.order) {
    const node = plan.nodes[id]!, effect = node.effect
    if (!effect) { bounds.set(id, owner); continue }
    const input = bounds.get(node.inputs[0]!) ?? owner, number = (key: string) => Number(drawingMLEffectValue(effect, key) ?? 0)
    let result = input
    if (effect.kind === 'cont' || effect.kind === 'blend') result = union(node.inputs.map(id => bounds.get(id) ?? owner))
    else if (effect.kind === 'blur' || effect.kind === 'glow' || effect.kind === 'alphaOutset') {
      const pad = Math.abs(number('rad')) * (effect.kind === 'alphaOutset' ? 1 : 3)
      result = { left: input.left - pad, top: input.top - pad, right: input.right + pad, bottom: input.bottom + pad }
      if (effect.kind === 'blur' && drawingMLEffectValue(effect, 'grow') === false) result = { left: Math.max(0, result.left), top: Math.max(0, result.top), right: Math.min(width, result.right), bottom: Math.min(height, result.bottom) }
    } else if (effect.kind === 'relOff') result = mapped(input, { a: 1, b: 0, c: 0, d: 1, e: number('tx') * width, f: number('ty') * height })
    else if (effect.kind === 'xfrm') result = mapped(input, { a: number('sx'), b: Math.tan(number('ky') * Math.PI / 180) * number('sx'),
      c: Math.tan(number('kx') * Math.PI / 180) * number('sy'), d: number('sy'), e: number('tx'), f: number('ty') })
    else if (['outerShdw', 'prstShdw', 'reflection'].includes(effect.kind)) {
      const common = { kind: 'outer' as const, color: effect.colors?.[0]?.color ?? '#000000', opacity: 1, blur: number('blurRad'), distance: number('dist'), angle: number('dir'),
        scaleX: Number(drawingMLEffectValue(effect, 'sx') ?? 1), scaleY: Number(drawingMLEffectValue(effect, 'sy') ?? 1),
        skewX: number('kx'), skewY: number('ky'), alignment: String(drawingMLEffectValue(effect, 'algn') ?? 'b') as SheetShapeEffectAlignment,
        rotateWithShape: drawingMLEffectValue(effect, 'rotWithShape') !== false }
      const shadows = effect.kind === 'prstShdw' ? sheetShapePresetShadows({ ...common, kind: 'preset', preset: String(drawingMLEffectValue(effect, 'prst')) })
        : [{ ...common, ...(effect.kind === 'reflection' ? { scaleY: -Math.abs(common.scaleY) } : {}) }]
      result = union([input, ...shadows.map(shadow => mapped(input, sheetShapeEffectMatrix(width, height, shadow, rotation), shadow.blur * 3))])
    }
    if (!Object.values(result).every(value => Number.isFinite(value) && Math.abs(value) <= 1e9)) throw new RangeError('DrawingML 效果边界超过可表示范围。')
    bounds.set(id, result)
  }
  return bounds.get(plan.output) ?? owner
}
function make(canvas: HTMLCanvasElement, options: ShapeSurfaceOptions): HTMLCanvasElement {
  const result = (options.createCanvas ?? (() => canvas.ownerDocument.createElement('canvas')))(); result.width = canvas.width; result.height = canvas.height; return result
}
function context(canvas: HTMLCanvasElement): CanvasRenderingContext2D { const result = canvas.getContext('2d'); if (!result) throw new Error('无法创建形状效果位图。'); return result }
function transform(target: CanvasRenderingContext2D, matrix: DrawingAffineMatrix, options: ShapeSurfaceOptions): void {
  const { originX, originY, ratioX, ratioY } = options
  target.setTransform(matrix.a, matrix.b * ratioY / ratioX, matrix.c * ratioX / ratioY, matrix.d,
    (matrix.a * originX + matrix.c * originY + matrix.e - originX) * ratioX,
    (matrix.b * originX + matrix.d * originY + matrix.f - originY) * ratioY)
}
/** Effects use the completed alpha surface, so all glyphs and geometry share
 * one shadow/glow/reflection mask. Every temporary backing store is accounted
 * and released; neither canvas nor derived masks enter the author model. */
export function applySheetShapeSurfaceEffects(canvas: HTMLCanvasElement, options: ShapeSurfaceOptions, effects?: SheetShapeEffects): void {
  if (!effects || !effects.shadow && !effects.glow && !effects.reflection && !effects.softEdge && !effects.shape3d?.depth && !effects.shape3d?.topBevel?.width && !effects.shape3d?.bottomBevel?.width && !effects.shape3d?.contourWidth) return
  const bytes = canvas.width * canvas.height * 4, count = effects.reflection || effects.shadow?.kind === 'inner' ? 3 : 2
  if (!Number.isSafeInteger(bytes * count) || bytes * count > options.budget) throw new RangeError('形状效果临时位图超过工作内存预算。')
  const source = make(canvas, options)
  let allocatedMask: HTMLCanvasElement | undefined
  try {
    const mask = allocatedMask = make(canvas, options)
    const target = context(canvas), paint = context(mask), sourcePaint = context(source), scale = Math.max(options.ratioX, options.ratioY)
    sourcePaint.drawImage(canvas, 0, 0)
    const tint = (color: string, inverse = false) => {
      paint.setTransform(1, 0, 0, 1, 0, 0); paint.globalAlpha = 1; paint.filter = 'none'; paint.globalCompositeOperation = 'source-over'; paint.clearRect(0, 0, mask.width, mask.height)
      if (inverse) { paint.fillStyle = color; paint.fillRect(0, 0, mask.width, mask.height); paint.globalCompositeOperation = 'destination-out'; paint.drawImage(source, 0, 0) }
      else { paint.drawImage(source, 0, 0); paint.globalCompositeOperation = 'source-in'; paint.fillStyle = color; paint.fillRect(0, 0, mask.width, mask.height) }
      paint.globalCompositeOperation = 'source-over'
    }
    const projection = sheetShapeSceneProjection(options.width, options.height, effects)
    const bevel = projection.bevel
    if (bevel > 0) {
      const dx = (projection.light.x || -1) * bevel * options.ratioX, dy = (projection.light.y || -1) * bevel * options.ratioY
      for (const [color, x, y] of [['rgba(255,255,255,.65)', dx, dy], ['rgba(0,0,0,.4)', -dx, -dy]] as const) {
        tint(color); paint.globalCompositeOperation = 'destination-out'; paint.drawImage(source, x, y)
        paint.globalCompositeOperation = 'source-over'; sourcePaint.drawImage(mask, 0, 0)
      }
    }
    const depth = projection.depth, distance = Math.hypot(depth.x, depth.y)
    if (distance > .01) {
      tint(effects.shape3d?.extrusionColor ?? '#444444'); sourcePaint.globalCompositeOperation = 'destination-over'
      const draws = Math.min(64, Math.max(1, Math.ceil(distance)))
      for (let index = 1; index <= draws; index++) sourcePaint.drawImage(mask, -depth.x * index / draws * options.ratioX, -depth.y * index / draws * options.ratioY)
      sourcePaint.globalCompositeOperation = 'source-over'
    }
    const contour = effects.shape3d?.contourWidth ?? 0
    if (contour > 0) {
      tint(effects.shape3d?.contourColor ?? '#000000'); sourcePaint.globalCompositeOperation = 'destination-over'
      for (let index = 0; index < 8; index++) {
        const angle = index * Math.PI / 4; sourcePaint.drawImage(mask, Math.cos(angle) * contour * options.ratioX, Math.sin(angle) * contour * options.ratioY)
      }
      sourcePaint.globalCompositeOperation = 'source-over'
    }
    // Soften the owner alpha before deriving any shadow/glow/reflection. A
    // final owner mask would incorrectly erase those pixels outside the body.
    if (effects.softEdge) {
      tint('#000000'); sourcePaint.save(); sourcePaint.globalCompositeOperation = 'destination-in'
      sourcePaint.filter = 'blur(' + effects.softEdge * scale + 'px)'; sourcePaint.drawImage(mask, 0, 0); sourcePaint.restore()
    }
    target.save(); target.setTransform(1, 0, 0, 1, 0, 0); target.globalCompositeOperation = 'source-over'; target.globalAlpha = 1; target.filter = 'none'
    try {
      target.clearRect(0, 0, canvas.width, canvas.height); target.drawImage(source, 0, 0)
      if (effects.glow?.opacity) { tint(effects.glow.color); target.setTransform(1, 0, 0, 1, 0, 0); target.globalCompositeOperation = 'destination-over'; target.globalAlpha = effects.glow.opacity; target.filter = `blur(${effects.glow.radius * scale}px)`; target.drawImage(mask, 0, 0); target.filter = 'none'; target.globalAlpha = 1 }
      for (const shadow of sheetShapePresetShadows(effects.shadow)) if (shadow.opacity) {
        tint(shadow.color, shadow.kind === 'inner')
        const matrix = sheetShapeEffectMatrix(options.width, options.height, shadow, options.rotation), inner = shadow.kind === 'inner' ? make(canvas, options) : undefined
        try {
          const drawing = inner ? context(inner) : target; drawing.save(); transform(drawing, matrix, options); drawing.globalAlpha = shadow.opacity; drawing.filter = `blur(${shadow.blur * scale}px)`
          if (!inner) drawing.globalCompositeOperation = 'destination-over'; drawing.drawImage(mask, 0, 0); drawing.restore()
          if (inner) { const layer = context(inner); layer.globalCompositeOperation = 'destination-in'; layer.drawImage(source, 0, 0); target.setTransform(1, 0, 0, 1, 0, 0); target.globalCompositeOperation = 'source-over'; target.drawImage(inner, 0, 0) }
        } finally { if (inner) inner.width = inner.height = 1 }
      }
      target.setTransform(1, 0, 0, 1, 0, 0); target.globalCompositeOperation = 'source-over'; target.globalAlpha = 1; target.filter = 'none'
      if (effects.reflection) {
        const reflection = effects.reflection, layer = make(canvas, options), drawing = context(layer)
        try {
          const matrix = sheetShapeEffectMatrix(options.width, options.height, { ...reflection, scaleY: reflection.scaleY === undefined ? -.5 : -Math.abs(reflection.scaleY) }, options.rotation)
          transform(drawing, matrix, options); drawing.filter = `blur(${(reflection.blur ?? 0) * scale}px)`; drawing.drawImage(source, 0, 0); drawing.setTransform(1, 0, 0, 1, 0, 0); drawing.filter = 'none'; drawing.globalCompositeOperation = 'destination-in'
          const box = mapped({ left: 0, top: 0, right: options.width, bottom: options.height }, matrix), angle = (reflection.fadeDirection ?? 90) * Math.PI / 180,
            cx = (box.left + box.right) / 2, cy = (box.top + box.bottom) / 2, extent = Math.abs((box.right - box.left) * Math.cos(angle)) + Math.abs((box.bottom - box.top) * Math.sin(angle)),
            dx = Math.cos(angle) * extent / 2, dy = Math.sin(angle) * extent / 2,
            fade = drawing.createLinearGradient((cx - dx - options.originX) * options.ratioX, (cy - dy - options.originY) * options.ratioY,
              (cx + dx - options.originX) * options.ratioX, (cy + dy - options.originY) * options.ratioY), start = reflection.startPosition ?? 0, end = reflection.endPosition ?? 1
          fade.addColorStop(start, `rgba(0,0,0,${reflection.startAlpha ?? .4})`); fade.addColorStop(Math.max(start, end), `rgba(0,0,0,${reflection.endAlpha ?? 0})`)
          drawing.fillStyle = fade; drawing.fillRect(0, 0, layer.width, layer.height); target.drawImage(layer, 0, 0)
        } finally { layer.width = layer.height = 1 }
      }
    } finally { target.restore() }
  } finally { source.width = source.height = 1; if (allocatedMask) allocatedMask.width = allocatedMask.height = 1 }
}
