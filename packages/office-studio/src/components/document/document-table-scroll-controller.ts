import type { DrawCommand } from '../../rendering/contracts'
import type { LayoutRect } from '../../features/document/layout/document-layout-types'
import { documentTableScrollbar, documentTableScrollbarOffset, documentTableWheelOffset,
  type DocumentTableViewport } from '../../features/document/layout/document-table-viewport'

type Point = Pick<LayoutRect, 'x' | 'y'>
const inside = (r: LayoutRect, p: Point) => r.width > 0 && r.height > 0 && p.x >= r.x && p.x <= r.x + r.width && p.y >= r.y && p.y <= r.y + r.height

interface ScrollHost {
  enabled(): boolean
  allowed?(tableId: string): boolean
  regions(): Iterable<DocumentTableViewport>
  scale(): number
  origin(): Point
  activeKey(): string | undefined
  element(): HTMLElement | null
  point(event: MouseEvent): Point | undefined
  offset(tableId: string, value: number): void
  draw(): void
}

export function createDocumentTableScrollController(host: ScrollHost) {
  let hover: string | undefined, hot = false
  let drag: { pointer: number; key: string; start: number; left: number; travel: number } | undefined
  const allowed = (item: DocumentTableViewport) => host.allowed?.(item.tableId) !== false
  const activeRegion = () => {
    const key = drag?.key ?? hover ?? host.activeKey()
    if (key) for (const item of host.regions()) if (item.key === key && allowed(item)) return item
  }
  function regionAt(point: Point) {
    let found: DocumentTableViewport | undefined
    for (const item of host.regions()) if (inside(item.visible ?? item, point) && allowed(item) && (!found || (item.depth ?? 0) >= (found.depth ?? 0))) found = item
    return found
  }
  // The strip from the table bottom to the track keeps the controller
  // active. Only the track consumes events, including a first direct press.
  function scrollbarAt(point: Point, bridge: boolean) {
    let match: { region: DocumentTableViewport; bar: NonNullable<ReturnType<typeof documentTableScrollbar>>; track: boolean } | undefined
    for (const region of host.regions()) {
      if (point.y < region.y + region.height || point.y > region.y + region.height + 14 / host.scale()) continue
      const bar = documentTableScrollbar(region, host.scale(), false)
      if (!bar || point.x < bar.track.x || point.x > bar.track.x + bar.track.width) continue
      const track = inside(bar.track, point)
      if (!track && !bridge || !allowed(region)) continue
      if (!match || track && !match.track || track === match.track && (region.depth ?? 0) >= (match.region.depth ?? 0)) {
        match = { region, bar, track }
      }
    }
    return match
  }
  function hoverRegion(key?: string, over = false) {
    if (hover === key && hot === over) return
    hover = key
    hot = over
    host.draw()
  }
  // DOM table controls are sibling surfaces of the document canvas. Moving
  // onto one keeps its own physical window active, without a hot thumb.
  function control(key?: string) {
    if (drag) return
    if (key && host.enabled()) {
      for (const region of host.regions()) {
        if (region.key === key && allowed(region)) { hoverRegion(key); return }
      }
    }
    hoverRegion()
  }
  function wheel(event: WheelEvent) {
    if (!host.enabled() || drag || event.defaultPrevented) return false
    const point = host.point(event), region = point && regionAt(point)
    if (!region) return false
    const offset = documentTableWheelOffset(region, event, host.scale())
    if (offset === undefined) return false
    event.preventDefault()
    event.stopPropagation()
    hoverRegion(region.key)
    host.offset(region.tableId, offset)
    return true
  }
  function down(event: PointerEvent) {
    if (drag || !host.enabled() || event.button !== 0 || event.isPrimary === false) return false
    const element = host.element(), point = host.point(event)
    const hit = point && scrollbarAt(point, false)
    if (!point || !element || !hit) return false
    const { region } = hit
    const bar = documentTableScrollbar(region, host.scale(), true)!
    event.preventDefault()
    event.stopPropagation?.()
    hoverRegion(region.key, true)
    if (inside(bar.thumb, point)) {
      try { element.setPointerCapture(event.pointerId) } catch { cancel(); return true }
      drag = { pointer: event.pointerId, key: region.key, start: point.x, left: region.scrollLeft, travel: bar.travel }
      host.draw()
    } else {
      const jump = point.x < bar.thumb.x ? -region.width : region.width
      host.offset(region.tableId, Math.min(region.maxScroll, Math.max(0, region.scrollLeft + jump)))
    }
    return true
  }
  function move(event: PointerEvent) {
    if (drag && drag.pointer !== event.pointerId) return true
    if (!host.enabled()) { cancel(); return false }
    const point = host.point(event)
    if (drag) {
      const region = activeRegion()
      if (!point || !region) { cancel(); return true }
      event.preventDefault()
      event.stopPropagation?.()
      host.offset(region.tableId, documentTableScrollbarOffset(region, drag.left, point.x - drag.start, drag.travel))
      return true
    }
    if (!point) { hoverRegion(); return false }
    const bar = scrollbarAt(point, true)
    if (bar) {
      hoverRegion(bar.region.key, bar.track)
      if (bar.track) event.stopPropagation?.()
      return bar.track
    }
    hoverRegion(regionAt(point)?.key)
    return false
  }
  function cancel() {
    const element = host.element(), pointer = drag?.pointer
    drag = undefined
    if (pointer !== undefined && element?.hasPointerCapture(pointer)) element.releasePointerCapture(pointer)
    hoverRegion()
    if (pointer !== undefined) host.draw()
  }
  function end(event: PointerEvent) {
    if (!drag || drag.pointer !== event.pointerId) return false
    if (event.type === 'pointerup') move(event)
    cancel()
    if (event.type === 'pointerup') move(event)
    return true
  }
  function command(): DrawCommand | undefined {
    if (!host.enabled()) return
    const region = activeRegion(), scale = host.scale(), bar = region && documentTableScrollbar(region, scale, !!drag || hot)
    if (!bar) return
    const origin = host.origin(), { x, y, width, height } = bar.thumb, radius = Math.min(height, width) * scale / 2
    const left = origin.x + x * scale + radius, center = origin.y + (y + height / 2) * scale
    return { kind: 'line', x1: left, x2: left + Math.max(0, width * scale - 2 * radius), y1: center, y2: center,
      width: radius * 2, lineCap: 'round', color: `rgba(24, 28, 42, ${drag ? 0.4 : hot ? 0.3 : 0.2})` }
  }
  return { wheel, down, move, end, cancel, command, control, leave() { if (!drag) hoverRegion() }, get dragging() { return !!drag }, get draggingKey() { return drag?.key } }
}
