import { nextTick, onScopeDispose } from 'vue'
import type { PdfRectangle } from '../../features/pdf/pdf-link-model.ts'
import { bindPdfPointerLifetime, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'

/** Reveal a selected item only inside its own panel scroller. */
export function revealPdfPanelItem(element: HTMLElement, item: HTMLElement): void {
  const viewport = element.getBoundingClientRect(), bounds = item.getBoundingClientRect()
  const top = viewport.top + element.clientTop, bottom = top + element.clientHeight
  if (![top, bottom, bounds.top, bounds.bottom, element.scrollHeight].every(Number.isFinite)
    || element.clientHeight <= 0 || bounds.top >= top && bounds.bottom <= bottom) return
  const center = element.scrollTop + (bounds.top + bounds.bottom - top - bottom) / 2
  element.scrollTop = Math.max(0, Math.min(element.scrollHeight - element.clientHeight, center))
}

/** Nearest-edge scroll amount in client coordinates, including oversized links. */
export function pdfNearestEdge(start: number, end: number, low: number, high: number): number {
  if (![start, end, low, high].every(Number.isFinite) || end <= start || high <= low
    || start <= low && end >= high || start >= low && end <= high) return 0
  const large = end - start > high - low
  return (start < low) !== large ? start - low : end - high
}

/** Reveal the whole range where it fits; for a range larger than the viewport
 * keep its first fragment readable instead of scrolling to the middle of a gap. */
export function pdfRangeScrollDelta(paper: Pick<DOMRect, 'left' | 'top' | 'width' | 'height'>,
  view: Pick<DOMRect, 'left' | 'top' | 'width' | 'height'>, rectangles: readonly PdfRectangle[]) {
  const first = rectangles[0]
  if (!first || paper.width <= 0 || paper.height <= 0) return { left: 0, top: 0 }
  let x = first.x, y = first.y, right = x + first.width, bottom = y + first.height
  for (const r of rectangles) {
    x = Math.min(x, r.x); y = Math.min(y, r.y)
    right = Math.max(right, r.x + r.width); bottom = Math.max(bottom, r.y + r.height)
  }
  if ((right - x) * paper.width > view.width) { x = first.x; right = x + first.width }
  if ((bottom - y) * paper.height > view.height) { y = first.y; bottom = y + first.height }
  return {
    left: pdfNearestEdge(paper.left + x * paper.width, paper.left + right * paper.width, view.left, view.left + view.width),
    top: pdfNearestEdge(paper.top + y * paper.height, paper.top + bottom * paper.height, view.top, view.top + view.height),
  }
}

export function revealPdfViewportItem(viewport: HTMLElement, item: HTMLElement): void {
  const box = viewport.getBoundingClientRect(), region = item.getBoundingClientRect()
  const x = box.left + viewport.clientLeft, y = box.top + viewport.clientTop
  const left = pdfNearestEdge(region.left, region.right, x, x + viewport.clientWidth)
  const top = pdfNearestEdge(region.top, region.bottom, y, y + viewport.clientHeight)
  if (left || top) viewport.scrollBy({ left, top })
}

/** A DOM update may mount a remote selection. New input or a retired owner must
 * cancel that deferred reveal without moving focus or scrolling the document. */
export function usePdfPanelReveal(element: () => HTMLElement | undefined) {
  let pending: { lifetime: PdfPointerLifetime; release(): void } | undefined

  function cancel(): void {
    const before = pending
    pending = undefined
    before?.release()
  }

  async function reveal(current: () => boolean, apply: (element: HTMLElement) => void): Promise<void> {
    cancel()
    const host = element()
    if (!host) return
    const document = host.ownerDocument, sourceFocus = document.activeElement
    const lifetime = bindPdfPointerLifetime(host, cancel)
    let released = false
    const release = () => {
      if (released) return
      released = true
      lifetime.release()
      host.removeEventListener('wheel', cancel)
      host.removeEventListener('pointerdown', cancel)
      host.removeEventListener('keydown', cancel)
    }
    if (!lifetime.current()) { release(); return }
    const request = { lifetime, release }
    pending = request
    host.addEventListener('wheel', cancel, { passive: true })
    host.addEventListener('pointerdown', cancel)
    host.addEventListener('keydown', cancel)
    const nativeCurrent = () => {
      const active = document.activeElement
      return pending === request && element() === host && lifetime.current()
        && (!active || active === sourceFocus || active === document.body || active === document.documentElement)
    }
    try {
      await nextTick()
      if (!nativeCurrent()) return
      let accepted = false
      try { accepted = current() } catch { return }
      if (accepted && nativeCurrent()) apply(host)
    } finally {
      release()
      if (pending === request) pending = undefined
    }
  }

  onScopeDispose(cancel)
  return { reveal, cancel }
}
