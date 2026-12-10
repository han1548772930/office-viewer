import { onScopeDispose, shallowRef } from 'vue'
import { pdfThumbnailZoomDrag, type PdfThumbnailZoomGeometry, type PdfVisiblePageRegion } from '../../features/pdf/pdf-page-viewport.ts'
import { bindPdfPointerLifetime, capturePdfPointer, releasePdfPointer } from './pdf-pointer-lifetime.ts'

export interface PdfThumbnailZoomSession extends PdfThumbnailZoomGeometry {
  preview(active: boolean): void
  current(): boolean
  apply(percentage: number): boolean
}

export function usePdfThumbnailResize(begin: (id: string) => PdfThumbnailZoomSession | undefined) {
  const preview = shallowRef<{ id: string; region: PdfVisiblePageRegion }>()
  let dispose: (() => void) | undefined
  const cancel = () => dispose?.()
  onScopeDispose(cancel)
  function start(event: PointerEvent, id: string, region: PdfVisiblePageRegion | undefined) {
    if (event.button !== 0 || !event.isPrimary || !region || dispose) return
    const handle = event.currentTarget as HTMLElement, win = handle.ownerDocument.defaultView
    const rect = handle.parentElement?.getBoundingClientRect(), session = begin(id)
    if (!session || !rect?.width || !rect.height || !win || !session.current()) return
    event.preventDefault()
    const pointer = event.pointerId, size = { width: rect.width * region.width, height: rect.height * region.height }
    const life = bindPdfPointerLifetime(handle, cancel, pointer)
    const scope = new win.AbortController(), opts = { signal: scope.signal }
    let frame: number | undefined, lastZoom = session.start, x = event.clientX, y = event.clientY
    dispose = () => {
      dispose = undefined
      if (frame !== undefined) win.cancelAnimationFrame(frame)
      scope.abort(); life.release(); releasePdfPointer(handle, pointer); preview.value = undefined; session.preview(false)
    }
    if (!life.current() || !capturePdfPointer(handle, pointer)) { cancel(); return }
    session.preview(true)
    const apply = () => {
      frame = undefined
      if (!life.current() || !session.current()) { cancel(); return }
      const result = pdfThumbnailZoomDrag(session, region, size, x - event.clientX, y - event.clientY)
      if (result.zoom !== lastZoom && !session.apply(result.zoom)) { cancel(); return }
      if (!life.current() || !session.current()) { cancel(); return }
      lastZoom = result.zoom; preview.value = { id, region: result.region }
    }
    handle.addEventListener('pointermove', ev => {
      if (ev.pointerId !== pointer) return
      ev.preventDefault(); ev.stopPropagation()
      x = ev.clientX; y = ev.clientY
      if (frame === undefined) frame = win.requestAnimationFrame(apply)
    }, opts)
    handle.addEventListener('pointerup', ev => {
      if (ev.pointerId !== pointer) return
      ev.preventDefault(); ev.stopPropagation()
      if (frame !== undefined) { win.cancelAnimationFrame(frame); frame = undefined }
      if (x !== event.clientX || y !== event.clientY || ev.clientX !== x || ev.clientY !== y) {
        x = ev.clientX; y = ev.clientY; apply()
      }
      cancel()
    }, opts)
    handle.addEventListener('lostpointercapture', ev => { if (ev.pointerId === pointer) cancel() }, opts)
  }
  return { preview, start, cancel }
}
