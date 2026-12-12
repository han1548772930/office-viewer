import type { DrawCommand } from '../../rendering/contracts'
import type { LayoutRect } from '../../features/document/layout/document-layout-types'
import { documentTableScrollbar, documentTableScrollbarOffset, documentTableWheelOffset,
  type DocumentTableViewport } from '../../features/document/layout/document-table-viewport'

type Point = Pick<LayoutRect, 'x' | 'y'>
const inside = (r: LayoutRect, p: Point) => p.x >= r.x && p.x <= r.x + r.width && p.y >= r.y && p.y <= r.y + r.height

interface ScrollHost {
  enabled(): boolean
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
  const activeRegion = () => {
    const key = drag?.key ?? hover ?? host.activeKey()
    if (key) for (const item of host.regions()) if (item.key === key) return item
  }
  function regionAt(point: Point) {
    let found: DocumentTableViewport | undefined
    for (const item of host.regions()) if (inside(item, point)) found = item
    return found
  }
  function hoverRegion(key?: string, over = false) {
    if (hover === key && hot === over) return
    hover = key
    hot = over
    host.draw()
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
    const region = activeRegion(), element = host.element()
    if (!region || !element) return false
    const point = host.point(event), bar = documentTableScrollbar(region, host.scale(), hot)
    if (!point || !bar || !inside(bar.track, point)) return false
    event.preventDefault()
    if (inside(bar.thumb, point)) {
      try { element.setPointerCapture(event.pointerId) } catch { return true }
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
    const point = host.point(event), region = activeRegion()
    if (drag) {
      if (!point || !region) { cancel(); return true }
      event.preventDefault()
      host.offset(region.tableId, documentTableScrollbarOffset(region, drag.left, point.x - drag.start, drag.travel))
      return true
    }
    if (!point) return false
    const bar = region && documentTableScrollbar(region, host.scale(), false)
    if (region && bar && inside(bar.track, point)) { hoverRegion(region.key, true); return true }
    if (region && bar && point.y >= region.y && point.y < bar.track.y && point.x >= region.x && point.x <= region.x + region.width)
      hoverRegion(region.key)
    else hoverRegion(regionAt(point)?.key)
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
  return { wheel, down, move, end, cancel, command, leave() { if (!drag) hoverRegion() }, get dragging() { return !!drag }, get draggingKey() { return drag?.key } }
}
