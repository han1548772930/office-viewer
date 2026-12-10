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

// pdfs-ui 1.5.2 N_: palette drag uses the release point, not the ribbon press,
// as the origin. Never consume ordinary split-button clicks or touch scrolling.
export function bindPdfRibbonPlacementDrag(host: HTMLElement, binding: PaletteBinding): () => void {
  const view = host.ownerDocument.defaultView
  if (!view) return () => {}
  const win = view
  let cancelGesture: (() => void) | undefined
  let clearClick: (() => void) | undefined
  function down(event: PointerEvent) {
    if (event.button !== 0 || event.pointerType === 'touch' || !event.isPrimary || cancelGesture) return
    const button = event.target instanceof win.Element && event.target.closest('button')
    const item = button && button.closest<HTMLElement>('[data-ribbon-item]')
    if (!item || !button || button.disabled || button.classList.contains('ribbon-split-arrow')
      || !item.dataset.ribbonItem || item.dataset.ribbonEditorOwner !== binding.owner) return
    const target = binding.target(item.dataset.ribbonItem)
    if (!target || !target.current()) return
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
      const paper = binding.paper(), hit = host.ownerDocument.elementFromPoint(ev.clientX, ev.clientY)
      if (!paper || !hit || !paper.contains(hit)) return
      const r = paper.getBoundingClientRect()
      if (r.width && r.height) return { x: (ev.clientX - r.left) / r.width, y: (ev.clientY - r.top) / r.height }
    }
    win.addEventListener('pointermove', ev => {
      if (ev.pointerId !== event.pointerId) return
      if (!target.current()) { cancel(); return }
      if (!armed) {
        if (Math.hypot(ev.clientX - event.clientX, ev.clientY - event.clientY) < 4) return
        armed = target.begin()
        if (!armed || !target.current()) { cancel(); return }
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
      clearClick = () => { win.clearTimeout(timer); win.removeEventListener('click', suppress, true); clearClick = undefined }
      if (!point || !target.current() || binding.revision() !== sourceRevision || !target.active()) { cancel(); return }
      stop()
      if (!binding.place(point, sourceRevision) && target.owns() && target.active()) binding.cancel()
    }, capture)
    win.addEventListener('pointercancel', ev => { if (ev.pointerId === event.pointerId) cancel() }, capture)
    win.addEventListener('keydown', ev => { if (!ev.isComposing && ev.key === 'Escape') cancel() }, capture)
    win.addEventListener('blur', cancel, { signal: scope.signal })
  }
  win.addEventListener('pointerdown', down, true)
  return () => { win.removeEventListener('pointerdown', down, true); cancelGesture?.(); clearClick?.() }
}
