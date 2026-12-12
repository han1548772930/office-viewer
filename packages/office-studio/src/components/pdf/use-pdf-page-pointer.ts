import { onScopeDispose, shallowRef, watch } from 'vue'
import type { PdfAnnotation, PdfAnnotationBounds, PdfPoint } from '../../features/pdf/pdf-annotation-model.ts'
import type { PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfAnnotationStyle } from './pdf-annotation-tools.ts'
import { movedObjectBounds, rotatedObjectAngle, type PdfObjectControl, type PdfObjectTool } from './pdf-content-interaction.ts'
import { bindPdfPointerLifetime, capturePdfPointer, releasePdfPointer, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'
import type { PdfPagePoint } from './pdf-text-selection.ts'

export interface PdfAnnotationPlacement { bounds: PdfAnnotationBounds; angle: number }

export function projectAnnotationGesture(item: PdfAnnotation, handle: PdfObjectControl | undefined,
  origin: PdfPagePoint, point: PdfPagePoint, width: number, height: number): PdfAnnotationPlacement {
  const bounds = item.frame?.bounds ?? item.bounds, angle = item.frame?.angle ?? 0
  if (handle === 'rotate') return { bounds, angle: rotatedObjectAngle(bounds, origin, point, width, height, angle) }
  let dx = point.x - origin.x, dy = point.y - origin.y
  if (!handle) {
    // Keep both the original frame and the projected vertices inside the visible page.
    dx = Math.max(-item.bounds[0], Math.min(1 - item.bounds[2], dx))
    dy = Math.max(-item.bounds[1], Math.min(1 - item.bounds[3], dy))
  }
  return { bounds: movedObjectBounds(bounds, dx, dy, width, height, handle, angle), angle }
}

export interface PdfPagePointerContext {
  owner: unknown
  page: PdfPage
  revision: number
  width: number
  height: number
  enabled: boolean
  region?: 'link' | 'form' | 'redact'
  annotation?: 'ink' | 'text'
  style?: PdfAnnotationStyle
  marking: boolean
  filling: boolean
  objectTool?: PdfObjectTool | null
  stampMovable: boolean
  annotationTransformable?: boolean
  startText?: (point: PdfPagePoint, extend: boolean) => boolean
}

export function usePdfPagePointer(options: {
  context: () => PdfPagePointerContext
  valid?: (context: PdfPagePointerContext) => boolean
  selectedAnnotation: () => string | undefined
  annotationHit?: (point: PdfPagePoint, pointerType: string) => { item: PdfAnnotation; handle?: PdfObjectControl } | undefined
  applyAnnotation?: (id: string, placement: PdfAnnotationPlacement, revision: number) => void
  stampAt: (point: PdfPagePoint) => PdfAnnotation | undefined
  selectStamp: (id: string) => boolean | void
  placeRegion: (region: PdfRectangle) => void
  moveStamp: (id: string, bounds: PdfAnnotationBounds, revision: number) => void
  moveText: (point: PdfPagePoint) => void
  textSettled: () => void
  drawInk: (points: readonly PdfPoint[]) => void
  placeNote: (point: PdfPoint) => void
}) {
  interface Press { context: PdfPagePointerContext; element: HTMLElement; clientX: number; clientY: number }
  interface Gesture extends Press {
    pointerId: number
    origin: PdfPagePoint
    point: PdfPagePoint
    lifetime: PdfPointerLifetime
    kind: 'click' | 'region' | 'note' | 'text' | 'ink' | 'stamp' | 'transform'
    moved: boolean
    points: PdfPoint[]
    annotationHit?: { item: PdfAnnotation; handle?: PdfObjectControl }
    stamp?: PdfAnnotation
    frame?: number
  }
  const draggedRegion = shallowRef<PdfRectangle>()
  const inkPreview = shallowRef<readonly PdfPoint[]>()
  const annotationPreview = shallowRef<PdfAnnotationPlacement>()
  const stampPreview = shallowRef<PdfAnnotationBounds>()
  const activeHandle = shallowRef<PdfObjectControl>()
  let gesture: Gesture | undefined, click: Press | undefined

  function same(before: Press): boolean {
    const a = before.context, b = options.context()
    return b.enabled && before.element.isConnected && options.valid?.(a) !== false && a.owner === b.owner && a.page === b.page
      && a.revision === b.revision && a.width === b.width && a.height === b.height
      && a.region === b.region && a.annotation === b.annotation && a.style === b.style
      && a.marking === b.marking && a.filling === b.filling && a.objectTool === b.objectTool
      && a.stampMovable === b.stampMovable && a.annotationTransformable === b.annotationTransformable && a.startText === b.startText
  }

  function current(before: Gesture): boolean {
    return same(before) && before.lifetime.current()
      && (!before.annotationHit || before.annotationHit.item.id === options.selectedAnnotation())
  }

  function cancel(pointerId?: number): void {
    const before = gesture
    if (pointerId !== undefined && (!before || before.pointerId !== pointerId)) return
    gesture = undefined
    activeHandle.value = undefined
    click = undefined
    draggedRegion.value = undefined
    inkPreview.value = undefined
    stampPreview.value = undefined
    annotationPreview.value = undefined
    if (!before) return
    before.lifetime.release()
    if (before.frame !== undefined) cancelAnimationFrame(before.frame)
    releasePdfPointer(before.element, before.pointerId)
  }

  function start(event: PointerEvent, element: HTMLElement, origin: PdfPagePoint): boolean {
    cancel()
    const context = options.context()
    if (!context.enabled || context.filling || context.objectTool || !event.isPrimary || event.button !== 0
      || ![origin.x, origin.y, context.width, context.height].every(Number.isFinite) || context.width <= 0 || context.height <= 0) return false
    const before: Press = { context, element, clientX: event.clientX, clientY: event.clientY }
    const annotationHit = context.annotationTransformable && !context.annotation && !context.region && !context.marking
      ? options.annotationHit?.(origin, event.pointerType) : undefined
    const stamp = annotationHit ? undefined : options.stampAt(origin)
    let kind: Gesture['kind']
    if (annotationHit) kind = 'transform'
    else if (stamp) {
      if (options.selectStamp(stamp.id) === false) return true
      kind = 'stamp'
    }
    else if (context.region) kind = 'region'
    else if (context.annotation) kind = context.annotation === 'ink' ? 'ink' : 'note'
    else kind = context.startText?.(origin, event.shiftKey) ? 'text' : 'click'
    // Selection commands and focus callbacks can synchronously change owners/history.
    if (!same(before)) return true
    const lifetime = bindPdfPointerLifetime(element, cancel, event.pointerId)
    const points: PdfPoint[] = kind === 'ink' ? [[clamp(origin.x), clamp(origin.y)]] : []
    const owner: Gesture = { ...before, pointerId: event.pointerId, origin, point: origin, lifetime, kind, moved: false, points, stamp, annotationHit }
    activeHandle.value = annotationHit?.handle
    gesture = owner
    if (!current(owner)) { cancel(); return true }
    if (kind !== 'click') {
      event.preventDefault()
      if (!capturePdfPointer(element, event.pointerId)) { cancel(); return true }
    }
    if (kind === 'ink') inkPreview.value = points
    return true
  }

  function update(owner: Gesture, event: PointerEvent): boolean {
    const rect = owner.element.getBoundingClientRect()
    if (![event.clientX, event.clientY, rect.left, rect.top, rect.width, rect.height].every(Number.isFinite)
      || rect.width <= 0 || rect.height <= 0) return false
    owner.point = { x: clamp((event.clientX - rect.left) / rect.width), y: clamp((event.clientY - rect.top) / rect.height) }
    if (Math.hypot(event.clientX - owner.clientX, event.clientY - owner.clientY) > 4) owner.moved = true
    if (owner.kind === 'ink' && owner.points.length < 8192) {
      const last = owner.points[owner.points.length - 1]!
      if (Math.hypot((owner.point.x - last[0]) * owner.context.width, (owner.point.y - last[1]) * owner.context.height) >= 1.5) {
        owner.points.push([owner.point.x, owner.point.y])
      }
    }
    return true
  }

  function rectangle({ origin, point }: Gesture): PdfRectangle {
    return { x: Math.min(origin.x, point.x), y: Math.min(origin.y, point.y), width: Math.abs(point.x - origin.x), height: Math.abs(point.y - origin.y) }
  }

  function annotationPlacement(owner: Gesture): PdfAnnotationPlacement {
    const { item, handle } = owner.annotationHit!
    return projectAnnotationGesture(item, handle, owner.origin, owner.point, owner.context.width, owner.context.height)
  }

  function stampBounds(owner: Gesture): PdfAnnotationBounds {
    return movedObjectBounds(owner.stamp!.bounds, owner.point.x - owner.origin.x, owner.point.y - owner.origin.y, owner.context.width, owner.context.height)
  }

  function move(event: PointerEvent): boolean {
    const owner = gesture
    if (!owner || owner.pointerId !== event.pointerId) return false
    if (!current(owner) || !update(owner, event)) { cancel(); return true }
    if (owner.kind === 'click' || owner.frame !== undefined) return true
    owner.frame = requestAnimationFrame(() => {
      owner.frame = undefined
      if (gesture !== owner) return
      if (!current(owner)) { cancel(); return }
      if (owner.kind === 'region') draggedRegion.value = rectangle(owner)
      else if (owner.kind === 'transform') annotationPreview.value = annotationPlacement(owner)
      else if (owner.kind === 'stamp') stampPreview.value = stampBounds(owner)
      else if (owner.kind === 'text' && owner.moved) options.moveText(owner.point)
      else if (owner.kind === 'ink') inkPreview.value = owner.points.slice()
    })
    return true
  }

  function end(event: PointerEvent): boolean {
    const owner = gesture
    if (!owner || owner.pointerId !== event.pointerId) return false
    if (!current(owner) || !update(owner, event)) { cancel(); return true }
    cancel()
    if (!same(owner)) return true
    if ((owner.kind === 'click' || owner.kind === 'text') && !owner.moved && !owner.context.marking) click = owner
    if (owner.kind === 'region') {
      const region = rectangle(owner)
      if (region.width * owner.context.width >= 3 && region.height * owner.context.height >= 3) options.placeRegion(region)
    } else if (owner.kind === 'transform') {
      if (options.selectedAnnotation() !== owner.annotationHit!.item.id) return true
      if (Math.hypot(event.clientX - owner.clientX, event.clientY - owner.clientY) >= 3) {
        options.applyAnnotation?.(owner.annotationHit!.item.id, annotationPlacement(owner), owner.context.revision)
      } else if (!owner.annotationHit!.handle) click = owner
    } else if (owner.kind === 'stamp') {
      if (Math.hypot(event.clientX - owner.clientX, event.clientY - owner.clientY) >= 3) {
        options.moveStamp(owner.stamp!.id, stampBounds(owner), owner.context.revision)
      }
    } else if (owner.kind === 'text') {
      if (owner.moved) options.moveText(owner.point)
      if (same(owner)) options.textSettled()
    } else if (owner.kind === 'ink') {
      const point: PdfPoint = [owner.point.x, owner.point.y]
      if (owner.points.length < 8192) owner.points.push(point)
      if (owner.points.some(other => other[0] !== point[0] || other[1] !== point[1])) options.drawInk(owner.points)
    } else if (owner.kind === 'note') options.placeNote([owner.point.x, owner.point.y])
    return true
  }

  function acceptClick(event: MouseEvent): boolean {
    const before = click
    click = undefined
    return !!before && same(before) && event.isTrusted && !event.defaultPrevented && event.button === 0
      && Math.hypot(event.clientX - before.clientX, event.clientY - before.clientY) <= 5
  }

  function leave(event: PointerEvent): void { if (gesture?.kind === 'click' && gesture.pointerId === event.pointerId) cancel() }
  watch(options.context, () => {
    if ((gesture && !current(gesture)) || (click && !same(click))) cancel()
  }, { flush: 'sync' })
  watch(options.selectedAnnotation, id => { if (gesture?.kind === 'stamp' && gesture.stamp?.id !== id || gesture?.annotationHit && gesture.annotationHit.item.id !== id) cancel() }, { flush: 'sync' })
  onScopeDispose(cancel)
  return { activeHandle, draggedRegion, inkPreview, stampPreview, annotationPreview, start, move, end, cancel, leave, acceptClick }
}

function clamp(value: number): number { return Math.max(0, Math.min(1, value)) }
