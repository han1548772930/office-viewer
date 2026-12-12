import type { LayoutRect } from './document-layout-types'

/** All coordinates here are CSS pixels. The panel portal and the workbench
 * can have different bottom edges, e.g. above a status bar or keyboard. */
export function documentTablePanelSpace(host: LayoutRect, visualTop: number, visualBottom: number) {
  const top = Math.max(host.y, visualTop)
  const bottom = Math.min(host.y + host.height, visualBottom)
  return { top, bottom, maxHeight: Math.max(0, bottom - top) * 0.6 }
}

export function documentTablePanelViewport(host: LayoutRect, space: ReturnType<typeof documentTablePanelSpace>, panel: LayoutRect) {
  const overlaps = panel.x < host.x + host.width && panel.x + panel.width > host.x && panel.y + panel.height > host.y
  const bottom = overlaps ? Math.min(space.bottom, panel.y) : space.bottom
  return { top: space.top - host.y, height: Math.max(0, bottom - space.top) }
}

/** Native scroll offsets, positive towards the end of the document. Reveal
 * the leading edge of an oversized physical table instead of its last cell. */
export function documentTablePanelScroll(target: LayoutRect, viewport: Pick<LayoutRect, 'width' | 'height'>) {
  function axis(start: number, extent: number, size: number) {
    if (size <= 0) return 0
    const inset = Math.min(16, size / 4)
    if (start < inset) return start - inset
    return Math.max(0, start + Math.min(extent, size - inset * 2) + inset - size)
  }
  return { x: axis(target.x, target.width, viewport.width), y: axis(target.y, target.height, viewport.height) }
}
