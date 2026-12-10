import { onScopeDispose, shallowRef } from 'vue'
import { pdfThumbnailZoomDrag, validPdfThumbnailRect, validPdfVisiblePageRegion, type PdfThumbnailZoomGeometry, type PdfVisiblePageRegion } from '../../features/pdf/pdf-page-viewport.ts'
import { bindPdfPointerLifetime, capturePdfPointer, pdfPointerElement, releasePdfPointer } from './pdf-pointer-lifetime.ts'

export interface PdfThumbnailZoomSession extends PdfThumbnailZoomGeometry {
  preview(active: boolean): void
  current(): boolean
  apply(percentage: number): boolean
}

export function usePdfThumbnailResize(begin: (id: string) => PdfThumbnailZoomSession | undefined) {
  const preview = shallowRef<{ id: string; region: PdfVisiblePageRegion }>()
  let dispose: (() => void) | undefined, disposed = false
  const cancel = () => dispose?.()
  onScopeDispose(() => { disposed = true; cancel() })
  function start(event: PointerEvent, id: string, visible: PdfVisiblePageRegion | undefined) {
    if (disposed || dispose || event.defaultPrevented || event.button !== 0 || !event.isPrimary || !visible
      || !validPdfVisiblePageRegion(visible) || ![event.clientX, event.clientY].every(Number.isFinite)) return
    const handle = pdfPointerElement(event.currentTarget), parent = handle?.parentElement, win = handle?.ownerDocument.defaultView
    const rect = parent?.getBoundingClientRect()
    if (!handle || !parent || !rect || !validPdfThumbnailRect(rect) || !win) return
    const region = { ...visible }, session = begin(id)
    if (!session || disposed || !session.current()) return
    const geometry = { page: { ...session.page }, viewport: { ...session.viewport }, start: session.start }
    const pointer = event.pointerId, size = { width: rect.width * region.width, height: rect.height * region.height }
    if (!pdfThumbnailZoomDrag(geometry, region, size, 0, 0)) return
    const scope = new win.AbortController(), opts = { signal: scope.signal }
    const document = handle.ownerDocument
    let active = true, startedPreview = false, frame: number | undefined, lastZoom = geometry.start, x = event.clientX, y = event.clientY
    let lastX = x, lastY = y
    const stop = () => {
      if (!active) return
      active = false
      if (dispose === stop) dispose = undefined
      if (frame !== undefined) win.cancelAnimationFrame(frame)
      frame = undefined; scope.abort(); life.release(); releasePdfPointer(handle, pointer)
      preview.value = undefined
      if (startedPreview) session.preview(false)
    }
    const life = bindPdfPointerLifetime(handle, stop, pointer)
    const current = () => {
      try {
        const next = parent.getBoundingClientRect()
        return active && life.current() && session.current() && handle.parentElement === parent
          && parent.ownerDocument === document && parent.isConnected && handle.getClientRects().length > 0
          && validPdfThumbnailRect(next) && next.left === rect.left && next.top === rect.top && next.width === rect.width && next.height === rect.height
      } catch { return false }
    }
    dispose = stop
    event.preventDefault(); event.stopPropagation()
    if (!current() || !capturePdfPointer(handle, pointer)) { stop(); return }
    startedPreview = true
    session.preview(true)
    if (!current()) { stop(); return }
    const apply = () => {
      frame = undefined
      if (!current()) { stop(); return }
      const sampleX = x, sampleY = y
      if (sampleX === lastX && sampleY === lastY) return
      const result = pdfThumbnailZoomDrag(geometry, region, size, sampleX - event.clientX, sampleY - event.clientY)
      if (!result || result.zoom !== lastZoom && !session.apply(result.zoom) || !current()) { stop(); return }
      lastX = sampleX; lastY = sampleY; lastZoom = result.zoom; preview.value = { id, region: result.region }
    }
    handle.addEventListener('pointermove', ev => {
      if (ev.pointerId !== pointer || !active) return
      ev.preventDefault(); ev.stopPropagation()
      if (![ev.clientX, ev.clientY].every(Number.isFinite)) { stop(); return }
      x = ev.clientX; y = ev.clientY
      if (frame === undefined) frame = win.requestAnimationFrame(apply)
    }, opts)
    handle.addEventListener('pointerup', ev => {
      if (ev.pointerId !== pointer || !active) return
      ev.preventDefault(); ev.stopPropagation()
      if (frame !== undefined) win.cancelAnimationFrame(frame)
      frame = undefined; x = ev.clientX; y = ev.clientY
      apply(); stop()
    }, opts)
    handle.addEventListener('lostpointercapture', ev => { if (ev.pointerId === pointer) stop() }, opts)
  }
  return { preview, start, cancel }
}
