import type { SheetShapeEffects } from '../../domain/sheet-shapes.ts'
import type { DrawingAffineMatrix } from '../../domain/drawing-affine.ts'

export interface ShapeSceneProjection { matrix: DrawingAffineMatrix; depth: { x: number; y: number }; bevel: number; light: { x: number; y: number }; material: string }
const degrees = (value: number | undefined, fallback = 0) => value === undefined ? fallback : Math.abs(value) > 360 ? value / 60000 : value
/** Orthographic projection of the declared 3D camera. Geometry stays in the
 * domain; Canvas only receives this derived paint transform and depth vector. */
export function sheetShapeSceneProjection(width: number, height: number, effects?: SheetShapeEffects): ShapeSceneProjection {
  const camera = effects?.scene3d?.camera, name = camera?.preset ?? 'orthographicFront', latitude = degrees(camera?.rotation?.latitude, /Above|Up|Top|Bird/i.test(name) ? 35 : /Below|Down|Bottom/i.test(name) ? -35 : /perspective/i.test(name) ? 15 : 0),
    longitude = degrees(camera?.rotation?.longitude, /Right/i.test(name) ? 35 : /Left/i.test(name) ? -35 : /isometric|perspective/i.test(name) && !/Front/i.test(name) ? 30 : 0), revolution = degrees(camera?.rotation?.revolution, /Roll|OffAxis/i.test(name) ? -12 : 0),
    pitch = latitude * Math.PI / 180, yaw = longitude * Math.PI / 180, roll = revolution * Math.PI / 180, zoom = camera?.zoom === undefined ? 1 : camera.zoom > 10 ? camera.zoom / 100000 : camera.zoom,
    ax = Math.cos(yaw), ay = Math.sin(yaw) * Math.sin(pitch), bx = 0, by = Math.cos(pitch), cos = Math.cos(roll), sin = Math.sin(roll),
    a = (ax * cos - ay * sin) * zoom, b = (ax * sin + ay * cos) * zoom, c = (bx * cos - by * sin) * zoom, d = (bx * sin + by * cos) * zoom,
    matrix = { a, b, c, d, e: width / 2 - a * width / 2 - c * height / 2, f: height / 2 - b * width / 2 - d * height / 2 },
    depth = effects?.shape3d?.depth ?? 0, zx = Math.sin(yaw), zy = -Math.sin(pitch) * Math.cos(yaw), light = effects?.scene3d?.light.direction ?? 'tl'
  return { matrix, depth: { x: (zx * cos - zy * sin) * depth, y: (zx * sin + zy * cos) * depth }, bevel: Math.max(effects?.shape3d?.topBevel?.width ?? 0, effects?.shape3d?.bottomBevel?.width ?? 0),
    light: { x: light.includes('l') ? -1 : light.includes('r') ? 1 : 0, y: light.includes('t') ? -1 : light.includes('b') ? 1 : 0 }, material: effects?.shape3d?.material ?? 'warmMatte' }
}
export function paintSheetShapeDepth(context: CanvasRenderingContext2D, path: Path2D, color: string, projection: ShapeSceneProjection): void {
  const length = Math.hypot(projection.depth.x, projection.depth.y); if (length < .01) return
  const count = Math.min(64, Math.max(1, Math.ceil(length))), darker = /metal|plastic/i.test(projection.material) ? .58 : .38
  context.save(); context.fillStyle = color
  for (let index = count; index > 0; index--) { context.save(); context.translate(-projection.depth.x * index / count, -projection.depth.y * index / count); context.fill(path); context.globalCompositeOperation = 'source-atop'; context.fillStyle = `rgba(0,0,0,${darker * index / count})`; context.fill(path); context.restore() }
  context.restore()
}
export function paintSheetShapeBevel(context: CanvasRenderingContext2D, path: Path2D, width: number, height: number, projection: ShapeSceneProjection): void {
  if (projection.bevel <= 0) return
  context.save(); context.clip(path)
  const light = projection.light, gradient = context.createLinearGradient(light.x < 0 ? 0 : width, light.y < 0 ? 0 : height, light.x < 0 ? width : 0, light.y < 0 ? height : 0)
  gradient.addColorStop(0, 'rgba(255,255,255,.78)'); gradient.addColorStop(.48, 'rgba(255,255,255,.1)'); gradient.addColorStop(.52, 'rgba(0,0,0,.05)'); gradient.addColorStop(1, 'rgba(0,0,0,.5)')
  context.strokeStyle = gradient; context.lineWidth = projection.bevel * 2; context.lineJoin = 'round'; context.stroke(path); context.restore()
}
export function paintSheetShapeInnerShadow(context: CanvasRenderingContext2D, path: Path2D, width: number, height: number, effects?: SheetShapeEffects, fillRule: CanvasFillRule = 'nonzero'): void {
  const shadow = effects?.shadow; if (shadow?.kind !== 'inner' || shadow.opacity <= 0) return
  const extent = Math.max(width, height) + shadow.blur * 4 + Math.abs(shadow.distance) * 2, outside = new Path2D()
  outside.rect(-extent, -extent, width + extent * 2, height + extent * 2); outside.addPath(path)
  context.save(); context.clip(path, fillRule)
  context.shadowColor = shadow.color; context.globalAlpha *= shadow.opacity; context.shadowBlur = shadow.blur
  context.shadowOffsetX = Math.cos(shadow.angle * Math.PI / 180) * shadow.distance; context.shadowOffsetY = Math.sin(shadow.angle * Math.PI / 180) * shadow.distance
  context.fillStyle = shadow.color; context.fill(outside, 'evenodd'); context.restore()
}
export function sheetShapeReflectionOffset(effects?: SheetShapeEffects): { x: number; y: number } {
  const reflection = effects?.reflection, angle = (reflection?.direction ?? 90) * Math.PI / 180, distance = reflection?.distance ?? 0
  return { x: Math.cos(angle) * distance, y: Math.sin(angle) * distance }
}
/** Reflection/soft-edge operate on one completed bitmap so compound SmartArt
 * children and text participate in the same declared effect. */
export function applySheetShapeBitmapEffects(canvas: HTMLCanvasElement, options: { originY: number; extentHeight: number; shapeHeight: number; dpr: number; budget: number }, effects?: SheetShapeEffects): void {
  const reflection = effects?.reflection, blur = effects?.softEdge ?? 0
  if (!reflection && !blur) return
  const bytes = canvas.width * canvas.height * 4
  if (bytes > options.budget) throw new RangeError('形状效果临时位图超过内存预算。')
  const source = document.createElement('canvas'); source.width = canvas.width; source.height = canvas.height
  try {
    const copy = source.getContext('2d'), context = canvas.getContext('2d'); if (!copy || !context) throw new Error('无法创建形状效果Canvas。')
    copy.drawImage(canvas, 0, 0)
    context.save(); context.setTransform(1, 0, 0, 1, 0, 0)
    if (blur > 0) { context.globalCompositeOperation = 'destination-in'; context.filter = `blur(${blur * options.dpr}px)`; context.drawImage(source, 0, 0); context.filter = 'none'; context.globalCompositeOperation = 'source-over' }
    if (reflection) {
      const scale = reflection.scaleY ?? .5, factor = Math.abs(scale) > 10 ? scale / 100000 : scale, start = reflection.startAlpha ?? .4, end = reflection.endAlpha ?? 0,
        offset = sheetShapeReflectionOffset(effects), baseline = (options.shapeHeight - options.originY + offset.y) * options.dpr, height = Math.max(1, options.shapeHeight * Math.abs(factor) * options.dpr), reflected = document.createElement('canvas')
      if (bytes * 2 > options.budget) throw new RangeError('形状反射临时位图超过内存预算。')
      reflected.width = canvas.width; reflected.height = canvas.height
      try {
        const target = reflected.getContext('2d'); if (!target) throw new Error('无法创建形状反射Canvas。')
        target.translate(offset.x * options.dpr, baseline + (options.shapeHeight - options.originY) * Math.abs(factor) * options.dpr); target.scale(1, -Math.abs(factor)); target.filter = `blur(${(reflection.blur ?? 0) * options.dpr}px)`; target.drawImage(source, 0, 0); target.setTransform(1, 0, 0, 1, 0, 0); target.filter = 'none'; target.globalCompositeOperation = 'destination-in'
        const fade = target.createLinearGradient(0, baseline, 0, baseline + height); fade.addColorStop(0, `rgba(0,0,0,${start})`); fade.addColorStop(1, `rgba(0,0,0,${end})`); target.fillStyle = fade; target.fillRect(0, baseline, reflected.width, height); target.clearRect(0, 0, reflected.width, baseline)
        context.drawImage(reflected, 0, 0)
      } finally { reflected.width = reflected.height = 1 }
    }
    context.restore()
  } finally { source.width = source.height = 1 }
}
