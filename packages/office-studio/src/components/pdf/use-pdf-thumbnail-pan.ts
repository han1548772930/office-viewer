import { onScopeDispose } from 'vue'
import { pdfThumbnailPanDrag, validPdfThumbnailRect, validPdfVisiblePageRegion, type PdfVisiblePageRegion } from '../../features/pdf/pdf-page-viewport.ts'
import { bindPdfPointerLifetime, capturePdfPointer, pdfPointerElement, releasePdfPointer } from './pdf-pointer-lifetime.ts'

export interface PdfThumbnailPanSession {
  current(): boolean
  apply(x: number, y: number): boolean
}

/** Fixed ef/Jd combines moves per frame and preserves the original grab offset. */
export function usePdfThumbnailPan(begin: (id: string) => PdfThumbnailPanSession | undefined) {
  let dispose: (() => void) | undefined, disposed = false
  const cancel = () => dispose?.()
  onScopeDispose(() => { disposed = true; cancel() })

  function start(event: PointerEvent, id: string, visible: PdfVisiblePageRegion | undefined): void {
    if (disposed || dispose || event.defaultPrevented || event.button !== 0 || !event.isPrimary || !visible
      || !validPdfVisiblePageRegion(visible) || ![event.clientX, event.clientY].every(Number.isFinite)) return
    const target = pdfPointerElement(event.currentTarget), parent = target?.parentElement
    const win = target?.ownerDocument.defaultView, rect = parent?.getBoundingClientRect()
    if (!target || !parent || !win || !rect || !validPdfThumbnailRect(rect)) return
    const region = { ...visible }, x = (event.clientX - rect.left) / rect.width, y = (event.clientY - rect.top) / rect.height
    if (!Number.isFinite(x) || !Number.isFinite(y) || x < region.x || x > region.x + region.width || y < region.y || y > region.y + region.height) return
    const session = begin(id)
    if (!session || disposed || !session.current()) return
    const pointer = event.pointerId, document = target.ownerDocument
    const grab = { x: (event.clientX - rect.left - region.x * rect.width) / Math.max(1, rect.width),
      y: (event.clientY - rect.top - region.y * rect.height) / Math.max(1, rect.height) }
    const scope = new win.AbortController(), opts = { signal: scope.signal }
    let active = true, frame: number | undefined, clientX = event.clientX, clientY = event.clientY
    let lastX = clientX, lastY = clientY
    const stop = () => {
      if (!active) return
      active = false
      if (dispose === stop) dispose = undefined
      if (frame !== undefined) win.cancelAnimationFrame(frame)
      frame = undefined; scope.abort(); life.release(); releasePdfPointer(target, pointer)
    }
    const life = bindPdfPointerLifetime(target, stop, pointer)
    const current = () => {
      try {
        const next = parent.getBoundingClientRect()
        return active && life.current() && session.current() && target.parentElement === parent
          && parent.ownerDocument === document && parent.isConnected && target.getClientRects().length > 0
          && validPdfThumbnailRect(next) && next.left === rect.left && next.top === rect.top && next.width === rect.width && next.height === rect.height
      } catch { return false }
    }
    dispose = stop
    event.preventDefault(); event.stopPropagation()
    if (!current() || !capturePdfPointer(target, pointer)) { stop(); return }
    const apply = () => {
      frame = undefined
      if (!current()) { stop(); return }
      const sampleX = clientX, sampleY = clientY
      if (sampleX === lastX && sampleY === lastY) return
      const next = pdfThumbnailPanDrag(region, rect, grab, sampleX, sampleY)
      if (!next || !session.apply(next.x, next.y) || !current()) { stop(); return }
      lastX = sampleX; lastY = sampleY
    }
    target.addEventListener('pointermove', ev => {
      if (ev.pointerId !== pointer || !active) return
      ev.preventDefault(); ev.stopPropagation()
      if (![ev.clientX, ev.clientY].every(Number.isFinite)) { stop(); return }
      clientX = ev.clientX; clientY = ev.clientY
      if (frame === undefined) frame = win.requestAnimationFrame(apply)
    }, opts)
    target.addEventListener('pointerup', ev => {
      if (ev.pointerId !== pointer || !active) return
      ev.preventDefault(); ev.stopPropagation()
      if (frame !== undefined) win.cancelAnimationFrame(frame)
      frame = undefined; clientX = ev.clientX; clientY = ev.clientY
      apply(); stop()
    }, opts)
    target.addEventListener('lostpointercapture', ev => { if (ev.pointerId === pointer) stop() }, opts)
  }
  return { start, cancel }
}
