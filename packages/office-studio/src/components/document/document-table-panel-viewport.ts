import { documentTablePanelSpace, documentTablePanelViewport } from '../../features/document/layout/document-table-panel'

export interface DocumentTablePanelSurface { element: HTMLElement; dragging: boolean }

/** Own only the Docs canvas and the actual drawer surface, never its portal.
 * Keep the outer flex item untouched so ResizeObserver cannot feed back. */
export function attachDocumentTablePanel(container: HTMLElement, canvas: HTMLElement, panel: HTMLElement,
  dragging: () => boolean, reveal: () => void) {
  const win = container.ownerDocument.defaultView
  if (!win || panel.ownerDocument !== container.ownerDocument) return
  const visual = win.visualViewport
  const original = { top: canvas.style.top, bottom: canvas.style.bottom, height: canvas.style.height }
  const panelStyle = { bottom: panel.style.bottom, maxHeight: panel.style.maxHeight }
  let height = container.getBoundingClientRect().height, pending = false, measureFrame = 0, settleFrame = 0
  const cancelReveal = () => { pending = false }
  const measure = () => {
    if (!canvas.isConnected || !panel.isConnected) return
    const host = container.getBoundingClientRect()
    const top = visual?.offsetTop ?? 0, bottom = top + (visual?.height ?? win.innerHeight)
    const space = documentTablePanelSpace(host, top, bottom)
    const parent = panel.offsetParent
    const base = parent && win.getComputedStyle(panel).position !== 'fixed' ? parent.getBoundingClientRect().bottom : win.innerHeight
    panel.style.bottom = `${Math.max(0, base - bottom)}px`
    panel.style.maxHeight = `${space.maxHeight}px`
    const next = documentTablePanelViewport(host, space, panel.getBoundingClientRect())
    if (next.height < height - 1) pending = true
    else if (next.height > height + 1) pending = false
    height = next.height
    Object.assign(canvas.style, { top: `${next.top}px`, bottom: 'auto', height: `${height}px` })
    win.cancelAnimationFrame(settleFrame)
    settleFrame = win.requestAnimationFrame(() => {
      settleFrame = win.requestAnimationFrame(() => {
        if (!pending || dragging() || !canvas.isConnected || !panel.isConnected) return
        pending = false
        reveal()
      })
    })
  }
  const schedule = () => {
    win.cancelAnimationFrame(measureFrame)
    measureFrame = win.requestAnimationFrame(measure)
  }
  const observer = new win.ResizeObserver(schedule)
  observer.observe(container)
  observer.observe(panel)
  visual?.addEventListener('resize', schedule)
  visual?.addEventListener('scroll', schedule)
  win.addEventListener('resize', schedule)
  panel.addEventListener('transitionend', schedule)
  panel.addEventListener('animationend', schedule)
  canvas.addEventListener('pointerdown', cancelReveal, true)
  schedule()
  return { schedule, dispose() {
    win.cancelAnimationFrame(measureFrame)
    win.cancelAnimationFrame(settleFrame)
    observer.disconnect()
    visual?.removeEventListener('resize', schedule)
    visual?.removeEventListener('scroll', schedule)
    win.removeEventListener('resize', schedule)
    panel.removeEventListener('transitionend', schedule)
    panel.removeEventListener('animationend', schedule)
    canvas.removeEventListener('pointerdown', cancelReveal, true)
    Object.assign(canvas.style, original)
    Object.assign(panel.style, panelStyle)
  } }
}
