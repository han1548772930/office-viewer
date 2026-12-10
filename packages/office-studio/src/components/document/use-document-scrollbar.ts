import { getCurrentInstance, onDeactivated, onScopeDispose, shallowRef, watch } from 'vue'
import type { DocumentModel } from '../../domain/model'
import type { DocumentViewport } from '../../features/document/rendering/document-scene'
import type { DocumentScrollbarAxis, DocumentScrollbarConfig } from '../../features/document/controllers/document-scrollbar'
import { documentScrollbarContains, documentScrollbarGeometry, documentScrollbarHit, documentScrollbarOffsetAt } from '../../features/document/controllers/document-scrollbar'
import { officeEmbedClientPoint } from '../../features/embedding/office-embed-client-point'

export interface DocumentScrollbarOwner {
  model: () => DocumentModel
  root: () => HTMLDivElement | null
  viewport: () => DocumentViewport
  config: () => DocumentScrollbarConfig | undefined
  user: () => string | undefined
  host: () => unknown
  active: () => boolean
  page: () => number | undefined
  changed: (phase: 'dragging' | 'end') => void
  redraw: () => void
}
interface Drag {
  pointerId: number; axis: DocumentScrollbarAxis; root: HTMLDivElement
  source: DocumentModel; user: string | undefined; config: DocumentScrollbarConfig | undefined
  zoom: number; width: number; height: number; host: unknown
  pointerStart: number; thumbStart: number; pointer: number
}
export interface DocumentScrollbarTooltip { page: number; left: number; top: number }

export function useDocumentScrollbar(owner: DocumentScrollbarOwner) {
  const hover = shallowRef<DocumentScrollbarAxis>(), dragging = shallowRef<DocumentScrollbarAxis>()
  const tooltip = shallowRef<DocumentScrollbarTooltip>()
  let drag: Drag | undefined, frame = 0, hideTimer: ReturnType<typeof setTimeout> | undefined, disposed = false
  const enabled = () => !disposed && owner.active()
  const geometry = () => {
    const root = owner.root(), viewport = owner.viewport()
    return documentScrollbarGeometry({ width: viewport.width, height: viewport.height,
      contentWidth: root?.scrollWidth ?? 0, contentHeight: root?.scrollHeight ?? 0,
      scrollLeft: root?.scrollLeft ?? viewport.scrollLeft, scrollTop: root?.scrollTop ?? viewport.scrollTop }, owner.config(), hover.value)
  }
  const local = (event: Pick<PointerEvent, 'clientX' | 'clientY'>) => {
    const root = owner.root()
    return root ? officeEmbedClientPoint(root, event.clientX, event.clientY) : undefined
  }
  const current = (request: Drag) => {
    const viewport = owner.viewport()
    return enabled() && request.root.isConnected && request.root === owner.root() && request.source === owner.model()
      && request.user === owner.user() && request.config === owner.config() && request.zoom === viewport.zoom
      && request.width === viewport.width && request.height === viewport.height && request.host === owner.host()
  }
  function clearHideTimer() {
    if (hideTimer !== undefined) globalThis.clearTimeout(hideTimer)
    hideTimer = undefined
  }
  function updateTooltip() {
    clearHideTimer()
    const bar = geometry().vertical, page = owner.page()
    tooltip.value = page === undefined || !bar?.thumb ? undefined
      : { page, left: bar.thumb.x - 8, top: bar.thumb.y + bar.thumb.height / 2 }
  }
  function release(request: Drag) {
    if (request.root.hasPointerCapture(request.pointerId)) request.root.releasePointerCapture(request.pointerId)
  }
  function cancel() {
    const request = drag
    drag = undefined; dragging.value = undefined; hover.value = undefined
    cancelAnimationFrame(frame); frame = 0; clearHideTimer(); tooltip.value = undefined
    if (request) release(request)
    if (!disposed) owner.redraw()
  }
  function apply(request: Drag, phase: 'dragging' | 'end') {
    if (!current(request)) { cancel(); return }
    const bar = geometry()[request.axis]
    if (!bar?.thumb) { cancel(); return }
    const offset = documentScrollbarOffsetAt(bar, request.thumbStart + request.pointer - request.pointerStart)
    if (request.axis === 'vertical') request.root.scrollTop = offset
    else request.root.scrollLeft = offset
    owner.changed(phase)
    if (!current(request)) { cancel(); return }
    updateTooltip()
  }
  function pointerDown(event: PointerEvent): boolean {
    if (!enabled() || !owner.root()?.isConnected) return false
    if (drag) { event.preventDefault(); return true }
    const point = local(event), bars = geometry()
    if (!point || !documentScrollbarContains(bars, point)) return false
    event.preventDefault()
    const hit = documentScrollbarHit(bars, point), bar = hit && bars[hit.axis]
    if (event.button !== 0 || !hit || !bar?.thumb) return true
    cancel()
    if (hit.kind === 'track') {
      const position = hit.axis === 'vertical' ? point.y - bar.thumb.height / 2 : point.x - bar.thumb.width / 2
      const value = documentScrollbarOffsetAt(bar, position)
      const root = owner.root()!
      if (hit.axis === 'vertical') root.scrollTop = value
      else root.scrollLeft = value
      return true
    }
    const root = owner.root()!, viewport = owner.viewport()
    const position = hit.axis === 'vertical' ? point.y : point.x
    drag = { pointerId: event.pointerId, axis: hit.axis, root, source: owner.model(), user: owner.user(),
      config: owner.config(), zoom: viewport.zoom, width: viewport.width, height: viewport.height, host: owner.host(),
      pointerStart: position, pointer: position, thumbStart: hit.axis === 'vertical' ? bar.thumb.y : bar.thumb.x }
    dragging.value = hit.axis; hover.value = hit.axis
    root.setPointerCapture(event.pointerId)
    owner.redraw()
    return true
  }
  function pointerMove(event: PointerEvent): boolean {
    if (!enabled()) return false
    const request = drag, point = local(event)
    if (request) {
      if (event.pointerId !== request.pointerId) return true
      event.preventDefault()
      if (!point || !current(request)) { cancel(); return true }
      request.pointer = request.axis === 'vertical' ? point.y : point.x
      if (!frame) frame = requestAnimationFrame(() => { frame = 0; if (drag === request) apply(request, 'dragging') })
      return true
    }
    const bars = geometry(), hit = point && documentScrollbarHit(bars, point)
    const next = hit?.kind === 'thumb' ? hit.axis : undefined
    if (hover.value !== next) { hover.value = next; owner.redraw() }
    return !!point && documentScrollbarContains(bars, point)
  }
  function pointerUp(event: PointerEvent): boolean {
    const request = drag
    if (!request || request.pointerId !== event.pointerId) return false
    event.preventDefault()
    if (event.type !== 'pointerup' || !current(request)) { cancel(); return true }
    const point = local(event)
    if (point) request.pointer = request.axis === 'vertical' ? point.y : point.x
    cancelAnimationFrame(frame); frame = 0
    apply(request, 'end')
    if (drag !== request) return true
    drag = undefined; dragging.value = undefined
    release(request)
    const hit = point && documentScrollbarHit(geometry(), point)
    hover.value = hit?.kind === 'thumb' ? hit.axis : undefined
    hideTimer = globalThis.setTimeout(() => { hideTimer = undefined; tooltip.value = undefined }, 500)
    owner.redraw()
    return true
  }
  function lostCapture(event: PointerEvent) {
    if (drag?.pointerId === event.pointerId) cancel()
  }
  function leave() {
    if (!drag && hover.value !== undefined) { hover.value = undefined; owner.redraw() }
  }
  function contains(event: Pick<PointerEvent, 'clientX' | 'clientY'>) {
    if (!enabled()) return false
    const point = local(event)
    return !!point && documentScrollbarContains(geometry(), point)
  }
  watch([owner.model, owner.root, owner.user, owner.host, owner.active,
    () => owner.viewport().zoom, () => owner.viewport().width, () => owner.viewport().height], cancel, { flush: 'sync' })
  watch(owner.config, cancel, { deep: true, flush: 'sync' })
  if (getCurrentInstance()) onDeactivated(cancel)
  onScopeDispose(() => { disposed = true; cancel() })
  return { geometry, hover, dragging, tooltip, pointerDown, pointerMove, pointerUp, lostCapture, leave, contains, cancel }
}
