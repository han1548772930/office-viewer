import type { PdfPagePoint } from './pdf-text-selection.ts'

interface PaletteBinding {
  owner: string
  paper(): HTMLElement | null | undefined
  target(action: string): { owns(): boolean; current(): boolean; begin(): boolean; active(): boolean } | undefined
  revision(): number
  hover(point?: PdfPagePoint): void
  place(point: PdfPagePoint, revision: number): boolean
  cancel(): void
}

type PlacementRect = Readonly<Pick<DOMRectReadOnly, 'left' | 'top' | 'width' | 'height'>>

/** Inclusive page hit bounds from fixed pdfs-ui Ry, mapped into the existing normalized contract. */
export function pdfRibbonPlacementPoint(rect: PlacementRect, clientX: number, clientY: number): PdfPagePoint | undefined {
  if (![rect.left, rect.top, rect.width, rect.height, clientX, clientY].every(Number.isFinite)
    || rect.width <= 0 || rect.height <= 0) return
  const x = (clientX - rect.left) / rect.width, y = (clientY - rect.top) / rect.height
  if (!Number.isFinite(x) || !Number.isFinite(y) || x < 0 || x > 1 || y < 0 || y > 1) return
  return { x, y }
}

// Fixed pdfs-ui 1.6.3 Ry: four-pixel palette threshold, release-point placement,
// remembered options and click suppression. Ordinary clicks and touch keep their own paths.
export function bindPdfRibbonPlacementDrag(host: HTMLElement, binding: PaletteBinding): () => void {
  const document = host.ownerDocument, view = document.defaultView
  if (!view) return () => {}
  const win = view
  const connected = () => host.isConnected && host.ownerDocument === document && document.defaultView === win
    && document.visibilityState !== 'hidden'
  let cancelGesture: (() => void) | undefined
  let clearClick: (() => void) | undefined
  function down(event: PointerEvent) {
    if (!connected() || !Number.isFinite(event.clientX) || !Number.isFinite(event.clientY)
      || event.button !== 0 || event.pointerType === 'touch' || !event.isPrimary || cancelGesture) return
    const button = event.target instanceof win.Element && event.target.closest('button')
    const item = button && button.closest<HTMLElement>('[data-ribbon-item]')
    if (!item || !button || !button.isConnected || button.ownerDocument !== document || button.disabled || button.classList.contains('ribbon-split-arrow')
      || !item.dataset.ribbonItem || item.dataset.ribbonEditorOwner !== binding.owner) return
    const target = binding.target(item.dataset.ribbonItem)
    if (!target || !target.current()) return
    const current = () => connected() && button.isConnected && button.ownerDocument === document && !button.disabled
      && item.dataset.ribbonEditorOwner === binding.owner && target.current()
    const scope = new win.AbortController(), capture = { capture: true, signal: scope.signal }
    let armed = false, sourceRevision = binding.revision()
    const stop = () => {
      scope.abort(); cancelGesture = undefined; binding.hover(undefined)
    }
    const cancel = () => {
      stop()
      if (armed && target.owns() && target.active()) binding.cancel()
    }
    cancelGesture = cancel
    const locate = (ev: PointerEvent) => {
      if (!connected() || !Number.isFinite(ev.clientX) || !Number.isFinite(ev.clientY)) return
      const paper = binding.paper()
      if (!paper?.isConnected || paper.ownerDocument !== document) return
      const point = pdfRibbonPlacementPoint(paper.getBoundingClientRect(), ev.clientX, ev.clientY)
      if (!point) return
      const hit = document.elementFromPoint(ev.clientX, ev.clientY)
      if (hit && paper.contains(hit)) return point
    }
    win.addEventListener('pointermove', ev => {
      if (ev.pointerId !== event.pointerId) return
      if (!current() || !Number.isFinite(ev.clientX) || !Number.isFinite(ev.clientY)
        || binding.revision() !== sourceRevision) { cancel(); return }
      if (!armed) {
        if (Math.hypot(ev.clientX - event.clientX, ev.clientY - event.clientY) < 4) return
        armed = target.begin()
        if (!armed || !current()) { cancel(); return }
        sourceRevision = binding.revision()
      }
      if (binding.revision() !== sourceRevision || !target.active()) { cancel(); return }
      binding.hover(locate(ev))
      ev.stopPropagation()
    }, capture)
    win.addEventListener('pointerup', ev => {
      if (ev.pointerId !== event.pointerId) return
      const point = locate(ev)
      if (!armed) { stop(); return }
      ev.preventDefault(); ev.stopPropagation()
      const suppress = (click: MouseEvent) => {
        if (click.detail && (!(click instanceof win.PointerEvent) || click.pointerId === event.pointerId)) {
          click.preventDefault(); click.stopImmediatePropagation()
        }
      }
      clearClick?.()
      win.addEventListener('click', suppress, true)
      const timer = win.setTimeout(() => clearClick?.(), 0)
      clearClick = () => { win.clearTimeout(timer); win.removeEventListener('click', suppress, { capture: true }); clearClick = undefined }
      if (!point || !current() || binding.revision() !== sourceRevision || !target.active()) { cancel(); return }
      stop()
      if (!binding.place(point, sourceRevision) && target.owns() && target.active()) binding.cancel()
    }, capture)
    win.addEventListener('pointercancel', ev => { if (ev.pointerId === event.pointerId) cancel() }, capture)
    win.addEventListener('pointerout', ev => { if (ev.pointerId === event.pointerId && !ev.relatedTarget) binding.hover(undefined) }, capture)
    win.addEventListener('keydown', ev => { if (!ev.isComposing && ev.key === 'Escape') cancel() }, capture)
    win.addEventListener('blur', cancel, { signal: scope.signal })
    win.addEventListener('pagehide', cancel, { signal: scope.signal })
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') cancel() }, { signal: scope.signal })
  }
  win.addEventListener('pointerdown', down, true)
  return () => { win.removeEventListener('pointerdown', down, true); cancelGesture?.(); clearClick?.() }
}
