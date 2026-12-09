import { nextTick, onActivated, onDeactivated, onUnmounted, shallowRef, watch } from 'vue'
import { drawingAffineBounds, invertDrawingAffine, multiplyDrawingAffine, type DrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import { officeEmbedElementClientFrame } from '../../features/embedding/office-embed-client-point.ts'
import type { IRotationHandleObstacle } from '../../rendering/drawing-transformer-rotation.ts'

/** Convert a measured host frame into Canvas CSS pixels, including embedded affine hosts. */
export function sheetDrawingToolbarObstacle(host: DrawingAffineGeometry, toolbar: DrawingAffineGeometry): IRotationHandleObstacle | undefined {
  if (![host.width, host.height, toolbar.width, toolbar.height].every(Number.isFinite)
    || host.width <= 0 || host.height <= 0 || toolbar.width <= 0 || toolbar.height <= 0) return
  try {
    const bounds = drawingAffineBounds({ ...toolbar, matrix: multiplyDrawingAffine(invertDrawingAffine(host.matrix), toolbar.matrix) })
    if (![bounds.left, bounds.top, bounds.width, bounds.height].every(Number.isFinite) || bounds.width <= 0 || bounds.height <= 0) return
    return { x: bounds.left + bounds.width / 2, y: bounds.top + bounds.height / 2, radius: 0,
      bounds: { left: bounds.left, top: bounds.top, right: bounds.left + bounds.width, bottom: bounds.top + bounds.height } }
  } catch { return }
}

interface ToolbarObstacleContext {
  root(): HTMLElement | null | undefined
  hosts(): readonly (HTMLElement | null | undefined)[]
  owner(): string
  enabled(): boolean
}

/** Only measured, currently mounted toolbar hosts enter the existing rotation placement state. */
export function useSheetDrawingToolbarObstacles(context: ToolbarObstacleContext) {
  const obstacles = shallowRef<readonly IRotationHandleObstacle[]>([])
  let active = true, disposed = false, epoch = 0, frame: number | undefined, observer: ResizeObserver | undefined, mutations: MutationObserver | undefined
  function clear(): void {
    epoch++
    if (frame !== undefined) cancelAnimationFrame(frame)
    frame = undefined
    observer?.disconnect(); observer = undefined
    mutations?.disconnect(); mutations = undefined
    if (obstacles.value.length) obstacles.value = []
  }
  function measure(): void {
    frame = undefined
    const root = context.root(), next: IRotationHandleObstacle[] = []
    if (active && !disposed && context.enabled() && root?.isConnected && root.getClientRects().length) {
      try {
        const frame = officeEmbedElementClientFrame(root)
        for (const host of context.hosts()) {
          if (!host?.isConnected || !root.contains(host) || !host.getClientRects().length) continue
          const style = host.ownerDocument.defaultView?.getComputedStyle(host)
          if (!style || style.display === 'none' || style.visibility === 'hidden' || style.visibility === 'collapse' || style.opacity === '0') continue
          const obstacle = sheetDrawingToolbarObstacle(frame, officeEmbedElementClientFrame(host))
          if (obstacle) next.push(obstacle)
        }
      } catch { /* A detached or singular embedding cannot contribute a usable rectangle. */ }
    }
    if (JSON.stringify(next) !== JSON.stringify(obstacles.value)) obstacles.value = next
  }
  function schedule(): void {
    if (!active || disposed || !context.enabled() || frame !== undefined) return
    const owner = context.owner(), request = epoch
    frame = requestAnimationFrame(() => {
      if (request !== epoch || owner !== context.owner()) { frame = undefined; return }
      measure()
    })
  }
  function observe(): void {
    if (!active || disposed || !context.enabled()) return
    observer?.disconnect()
    mutations?.disconnect()
    if (typeof ResizeObserver !== 'undefined') {
      observer = new ResizeObserver(schedule)
      const root = context.root()
      if (root) observer.observe(root)
      for (const host of context.hosts()) if (host) observer.observe(host)
    }
    if (typeof MutationObserver !== 'undefined') {
      mutations = new MutationObserver(schedule)
      for (const host of context.hosts()) if (host) mutations.observe(host, { attributes: true, attributeFilter: ['style', 'class', 'hidden'] })
    }
    schedule()
  }
  watch([context.owner, context.enabled], () => {
    clear()
    const request = epoch
    void nextTick(() => { if (request === epoch) observe() })
  }, { flush: 'sync' })
  watch(() => [context.root(), ...context.hosts()], () => { clear(); observe() }, { flush: 'post' })
  onActivated(() => { active = true; void nextTick(observe) })
  onDeactivated(() => { active = false; clear() })
  onUnmounted(() => { disposed = true; clear() })
  return { obstacles, schedule }
}
