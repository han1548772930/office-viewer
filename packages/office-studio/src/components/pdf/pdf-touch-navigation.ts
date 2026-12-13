import { pdfPanStep, pdfPanVelocity, pdfPinch, type PdfPanSample, type PdfPinch } from '../../features/pdf/pdf-touch-navigation.ts'
import { capturePdfPointer, releasePdfPointer } from './pdf-pointer-lifetime.ts'

interface MobileCanvas {
  reader: boolean
  enabled(): boolean
  editing(target: Element, event: PointerEvent): boolean
  cancelEdit(): void
  zoom(): number
  preview(active: boolean): void
  commit(page: string, x: number, y: number, end: PdfPinch): void
}

/** Own only contacts originating on this viewport. Reader pan remains native. */
export function bindPdfTouchNavigation(view: HTMLElement, canvas: MobileCanvas) {
  const doc = view.ownerDocument, win = doc.defaultView!
  const pointers = new Map<number, PdfPanSample>()
  const samples: PdfPanSample[] = []
  let mode: 'tap' | 'edit' | 'pan' | 'zoom' | 'blocked' = 'tap'
  let suppress = false, frame: number | undefined, hold: number | undefined
  let pinch: { start: PdfPinch; end: PdfPinch; layer: HTMLElement; page: string; x: number; y: number; left: number; top: number } | undefined
  const stopFrame = () => { if (frame !== undefined) win.cancelAnimationFrame(frame); frame = undefined }
  const stopHold = () => { if (hold !== undefined) win.clearTimeout(hold); hold = undefined }
  function stopPreview(commit: boolean) {
    const last = pinch
    pinch = undefined
    if (!last) return
    stopFrame()
    last.layer.style.removeProperty('transform')
    canvas.preview(false)
    if (commit && canvas.enabled()) canvas.commit(last.page, last.x, last.y, last.end)
  }
  function cancel() {
    stopFrame()
    stopHold()
    stopPreview(false)
    if (pointers.size) {
      canvas.cancelEdit()
      if (!canvas.reader) for (const id of pointers.keys()) releasePdfPointer(view, id)
      suppress = true
    }
    pointers.clear()
    samples.length = 0
    mode = 'tap'
  }
  function startPreview() {
    const [a, b] = pointers.values()
    if (!a || !b) return
    const start = pdfPinch(a, b, canvas.zoom())
    const layer = view.querySelector<HTMLElement>('.pdf-page-strip')
    if (!layer) return
    let page: string | undefined, rect: DOMRect | undefined
    for (const paper of layer.querySelectorAll<HTMLElement>('[data-pdf-page-id] .pdf-page-canvas')) {
      const box = paper.getBoundingClientRect()
      if (!(box.width && box.height)) continue
      const parent = paper.closest<HTMLElement>('[data-pdf-page-id]')
      const contains = start.y >= box.top && start.y <= box.bottom
      if (contains || !rect || parent?.dataset.pdfCurrentPage === 'true') {
        page = parent?.dataset.pdfPageId
        rect = box
      }
      if (contains) break
    }
    if (!page || !rect) return
    const { left, top } = layer.getBoundingClientRect()
    pinch = { start, end: start, layer, page, left, top,
      x: (start.x - rect.left) / rect.width, y: (start.y - rect.top) / rect.height }
    canvas.preview(true)
    mode = 'zoom'
  }
  function draw() {
    frame = undefined
    if (!pinch) return
    if (!canvas.enabled() || !view.isConnected || view.ownerDocument !== doc || !view.contains(pinch.layer)) {
      cancel()
      return
    }
    const { start, end, layer, left, top } = pinch
    const ratio = end.percent / start.percent
    const dx = end.x - left - (start.x - left) * ratio
    const dy = end.y - top - (start.y - top) * ratio
    layer.style.transform = `translate(${dx}px, ${dy}px) scale(${ratio})`
  }
  function coast(time: number) {
    let velocity = pdfPanVelocity(samples)
    if (win.matchMedia?.('(prefers-reduced-motion: reduce)').matches) return
    const tick = (now: number) => {
      frame = undefined
      if (!canvas.enabled() || !view.isConnected || view.ownerDocument !== doc) return
      const step = pdfPanStep(velocity, now - time)
      time = now
      velocity = step.velocity
      view.scrollBy(step.dx, step.dy)
      if (Math.hypot(velocity.x, velocity.y) > .02)
        frame = win.requestAnimationFrame(tick)
    }
    if (Math.hypot(velocity.x, velocity.y) > .02) frame = win.requestAnimationFrame(tick)
  }
  function down(id: number, point: PdfPanSample, target: EventTarget | null, event?: PointerEvent): boolean {
    if (!(target instanceof win.Element) || target.closest('.pdf-viewport') !== view || !canvas.enabled()) return false
    if (!pointers.size) {
      if (event?.isPrimary === false || target.closest('button,a[href],input,textarea,select,[contenteditable="true"],[data-pdf-search-panel]')) return false
      stopFrame()
      samples.length = 0
      suppress = false
      mode = !event || canvas.editing(target, event) ? 'edit' : 'tap'
      pointers.set(id, point)
      if (event && mode === 'tap') hold = win.setTimeout(() => {
        if (mode !== 'tap' || !pointers.has(id) || !canvas.enabled()) return
        mode = 'blocked'
        suppress = true
        canvas.cancelEdit()
        target.dispatchEvent(new win.MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: point.x, clientY: point.y }))
      }, 500)
      return false
    }
    pointers.set(id, point)
    if (pointers.size === 2 && mode !== 'blocked') {
      stopHold()
      canvas.cancelEdit()
      suppress = true
      mode = 'blocked'
      startPreview()
    }
    if (!canvas.reader) for (const key of pointers.keys()) capturePdfPointer(view, key)
    return true
  }
  function move(id: number, point: PdfPanSample) {
    const previous = pointers.get(id)
    if (!previous) return false
    if (!canvas.enabled()) { cancel(); return true }
    if (mode === 'tap') {
      if (Math.hypot(previous.x - point.x, previous.y - point.y) < 6) return true
      stopHold()
      mode = 'pan'
      suppress = true
      canvas.cancelEdit()
      capturePdfPointer(view, id)
    }
    // Keep the last motion time when a stationary event arrives (pdfs-ui by.move).
    if (mode === 'pan' && point.x === previous.x && point.y === previous.y) return true
    pointers.set(id, point)
    if (pinch) {
      const [a, b] = pointers.values()
      if (a && b) pinch.end = pdfPinch(a, b, pinch.start)
      frame ??= win.requestAnimationFrame(draw)
    } else if (mode === 'pan') {
      const dx = previous.x - point.x, dy = previous.y - point.y, dt = point.time - previous.time
      if (dt > 0) {
        samples.push({ x: dx / dt, y: dy / dt, time: point.time })
        if (samples.length > 5) samples.shift()
      }
      view.scrollBy(dx, dy)
    }
    return mode !== 'edit'
  }
  function up(id: number, time: number) {
    const previous = pointers.get(id)
    if (!previous) return false
    stopHold()
    pointers.delete(id)
    const consumed = mode !== 'edit' && mode !== 'tap'
    if (mode === 'zoom') {
      mode = 'blocked'
      stopPreview(true)
    } else if (mode === 'pan' && time >= previous.time && time - previous.time < 80) coast(win.performance.now())
    if (!pointers.size) { mode = 'tap'; samples.length = 0 }
    return consumed
  }
  function eat(e: Event) { if (e.cancelable) e.preventDefault(); e.stopPropagation() }
  function pointer(e: PointerEvent) {
    if (e.pointerType !== 'touch') {
      if (e.type === 'pointerdown') { cancel(); suppress = false }
      return
    }
    const id = e.pointerId, point = { x: e.clientX, y: e.clientY, time: e.timeStamp }
    if (e.type === 'pointercancel') { if (pointers.has(id)) cancel(); return }
    if (e.type === 'pointerdown' ? down(id, point, e.target, e) : e.type === 'pointermove' ? move(id, point) : up(id, point.time)) eat(e)
  }
  function touch(e: TouchEvent) {
    if (!canvas.reader) { if (pointers.size > 1 && e.cancelable) e.preventDefault(); return }
    let consumed = false
    for (const entry of Array.from(e.changedTouches)) {
      const id = entry.identifier, point = { x: entry.clientX, y: entry.clientY, time: e.timeStamp }
      if (e.type === 'touchcancel') { if (pointers.has(id)) cancel(); continue }
      const used = e.type === 'touchstart' ? down(id, point, entry.target) : e.type === 'touchmove' ? move(id, point) : up(id, point.time)
      consumed ||= used
    }
    if (consumed && e.cancelable) e.preventDefault()
  }
  function gesture(e: Event) { if (pointers.size && e.cancelable) e.preventDefault() }
  function click(e: MouseEvent) { if (canvas.reader && 'pointerType' in e && e.pointerType !== 'touch') return; if (suppress && e.detail > 0) { suppress = false; eat(e) } }
  function hide() { if (doc.hidden) cancel() }
  function escape(e: KeyboardEvent) { if (!e.isComposing && e.key === 'Escape') cancel() }
  const controller = new win.AbortController()
  const options = { signal: controller.signal, capture: true, passive: false }
  if (!canvas.reader) {
    doc.addEventListener('pointerdown', pointer, options)
    doc.addEventListener('pointermove', pointer, options)
    doc.addEventListener('pointerup', pointer, options)
    doc.addEventListener('pointercancel', pointer, options)
  }
  view.addEventListener('touchstart', touch, options)
  view.addEventListener('touchmove', touch, options)
  view.addEventListener('touchend', touch, options)
  view.addEventListener('touchcancel', touch, options)
  view.addEventListener('gesturestart', gesture, options)
  view.addEventListener('gesturechange', gesture, options)
  view.addEventListener('click', click, options)
  doc.addEventListener('visibilitychange', hide, options)
  doc.addEventListener('keydown', escape, options)
  win.addEventListener('blur', cancel, options)
  win.addEventListener('pagehide', cancel, options)
  return { cancel, dispose() { controller.abort(); cancel() } }
}
