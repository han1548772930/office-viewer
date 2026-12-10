import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import type { WorksheetLifecycleCommandInput } from './sheet-worksheet-lifecycle.ts'
import { sameSheetTabContext, snapshotSheetTabContext, type SheetTabContext } from './sheet-tab-navigation.ts'
import { sheetTabDragSort, sheetTabDragTargetOrder, type SheetTabLayoutItem } from './sheet-tab-drag-sort.ts'

export const SHEET_TAB_LONG_PRESS_DELAY = 500
export interface SheetTabDragState { id: string; offsets: Readonly<Record<string, number>> }
interface SheetTabDragOptions {
  root(): HTMLElement | null
  order(): readonly string[]
  visibleIds(): readonly string[]
  context(): SheetTabContext
  allowed(): boolean
  preview(state: SheetTabDragState | undefined): void
  move(id: string, order: number, input: WorksheetLifecycleCommandInput): void
}
interface SheetTabDragSession {
  root: HTMLElement
  element: HTMLElement
  elements: HTMLElement[]
  window: Window
  owner: SheetTabContext
  order: string
  visible: string
  ids: string[]
  items: SheetTabLayoutItem[]
  source: number
  pointerId: number
  startX: number
  pointerX: number
  startScroll: number
  width: number
  rtl: boolean
  ready: boolean
  timer?: number
  frame?: number
  target: number
}

/** Owns the DOM gesture only; publication goes through the shared lifecycle command. */
export function createSheetTabDragController(options: SheetTabDragOptions) {
  let session: SheetTabDragSession | undefined, disposed = false
  function current(drag: SheetTabDragSession) {
    return !disposed && options.allowed() && options.root() === drag.root && drag.root.isConnected
      && drag.root.clientWidth === drag.width && drag.elements.every(element => element.isConnected && drag.root.contains(element))
      && JSON.stringify(options.order()) === drag.order && JSON.stringify(options.visibleIds()) === drag.visible
      && sameSheetTabContext(drag.owner, options.context())
  }
  function cancel() {
    const drag = session
    session = undefined
    options.preview(undefined)
    if (!drag) return
    if (drag.timer !== undefined) drag.window.clearTimeout(drag.timer)
    if (drag.frame !== undefined) drag.window.cancelAnimationFrame(drag.frame)
    const document = drag.root.ownerDocument
    document.removeEventListener('pointermove', movePointer, true)
    document.removeEventListener('pointerup', finishPointer, true)
    document.removeEventListener('pointercancel', cancelPointer, true)
    document.removeEventListener('keydown', escape, true)
    document.removeEventListener('visibilitychange', visibility)
    drag.window.removeEventListener('blur', cancel)
    drag.element.removeEventListener('lostpointercapture', lostCapture)
    if (drag.element.hasPointerCapture(drag.pointerId)) drag.element.releasePointerCapture(drag.pointerId)
  }
  function refresh() { if (session && !current(session)) cancel() }
  function update(drag: SheetTabDragSession) {
    const bounds = drag.root.getBoundingClientRect(), item = drag.items[drag.source]!
    const elementStart = drag.rtl ? -item.left - item.width : item.left
    const physicalStart = elementStart - drag.root.scrollLeft
    const pointerOffset = Math.max(bounds.left - physicalStart, Math.min(bounds.right - physicalStart - item.width, drag.pointerX - drag.startX))
    const logicalOffset = (pointerOffset + drag.root.scrollLeft - drag.startScroll) * (drag.rtl ? -1 : 1)
    const result = sheetTabDragSort(drag.items, drag.source, logicalOffset)
    drag.target = result.targetIndex
    const offsets = Object.fromEntries(drag.ids.map((id, index) => [id,
      index === drag.source ? pointerOffset : result.offsets[index]! * (drag.rtl ? -1 : 1)]))
    options.preview({ id: drag.ids[drag.source]!, offsets })
  }
  function frame() {
    const drag = session
    if (!drag || !drag.ready) return
    drag.frame = undefined
    if (!current(drag)) { cancel(); return }
    const bounds = drag.root.getBoundingClientRect(), item = drag.items[drag.source]!
    const physicalStart = (drag.rtl ? -item.left - item.width : item.left) - drag.startScroll
    const before = drag.startX - physicalStart, after = item.width - before
    let speed = 0
    if (drag.pointerX < bounds.left + before) speed = -Math.min((bounds.left + before - drag.pointerX) * .1, 50)
    else if (drag.pointerX > bounds.right - after) speed = Math.min((drag.pointerX - bounds.right + after) * .1, 50)
    if (speed) { drag.root.scrollLeft += speed; update(drag) }
    drag.frame = drag.window.requestAnimationFrame(frame)
  }
  function movePointer(event: PointerEvent) {
    const drag = session
    if (!drag || event.pointerId !== drag.pointerId) return
    if (!current(drag)) { cancel(); return }
    drag.pointerX = event.clientX
    if (drag.ready) { event.preventDefault(); update(drag) }
  }
  function finishPointer(event: PointerEvent) {
    const drag = session
    if (!drag || event.pointerId !== drag.pointerId) return
    const valid = drag.ready && current(drag)
    if (valid) { drag.pointerX = event.clientX; update(drag); event.preventDefault() }
    const targetOrder = valid ? sheetTabDragTargetOrder(options.order(), drag.ids, drag.target) : undefined
    cancel()
    const id = drag.ids[drag.source]!
    if (targetOrder === undefined || targetOrder === options.order().indexOf(id) || !current(drag)) return
    const owner = drag.owner
    const input: WorksheetLifecycleCommandInput = { unitId: owner.workbookId, expectedRevision: owner.revision,
      expectedHistoryGeneration: owner.historyGeneration, ...(owner.workbookId ? { host: { unitId: owner.workbookId, sheetId: owner.activeSheetId } } : {}) }
    options.move(id, targetOrder, bindWorkbookCommandGuard(input, () => {
      if (!current(drag)) throw new Error('拖动工作表的宿主、用户、内容或顺序已更改。')
    }))
  }
  function cancelPointer(event: PointerEvent) { if (event.pointerId === session?.pointerId) cancel() }
  function lostCapture(event: PointerEvent) { if (event.pointerId === session?.pointerId) cancel() }
  function escape(event: KeyboardEvent) {
    if (session && event.key === 'Escape' && !event.isComposing) { event.preventDefault(); event.stopPropagation(); cancel() }
  }
  function visibility() { if (session?.root.ownerDocument.hidden) cancel() }
  function start(event: PointerEvent, id: string) {
    cancel()
    const root = options.root(), window = root?.ownerDocument.defaultView, element = event.currentTarget
    const owner = snapshotSheetTabContext(options.context())
    if (disposed || event.defaultPrevented || event.button !== 0 || !event.isPrimary || !options.allowed()
      || !root?.isConnected || !window || !(element instanceof window.HTMLElement) || !root.contains(element) || owner.activeSheetId !== id) return
    const ids = [...options.visibleIds()], source = ids.indexOf(id)
    const elements = Array.from(root.querySelectorAll<HTMLElement>('[role="tab"]'))
    if (source < 0 || elements.length !== ids.length || elements.some((element, index) => element.dataset.sheetId !== ids[index])) return
    const rtl = window.getComputedStyle(root).direction === 'rtl'
    const items = elements.map((element, index) => {
      const bounds = element.getBoundingClientRect()
      return { id: ids[index]!, left: rtl ? -bounds.right - root.scrollLeft : bounds.left + root.scrollLeft, width: bounds.width }
    })
    if (items.some(item => item.width <= 0)) return
    const drag: SheetTabDragSession = { root, window, element, elements, owner, ids, items, source, pointerId: event.pointerId,
      startX: event.clientX, pointerX: event.clientX, startScroll: root.scrollLeft, width: root.clientWidth, rtl,
      order: JSON.stringify(options.order()), visible: JSON.stringify(ids), ready: false, target: source }
    session = drag
    const document = root.ownerDocument
    document.addEventListener('pointermove', movePointer, { capture: true, passive: false })
    document.addEventListener('pointerup', finishPointer, true)
    document.addEventListener('pointercancel', cancelPointer, true)
    document.addEventListener('keydown', escape, true)
    document.addEventListener('visibilitychange', visibility)
    window.addEventListener('blur', cancel)
    element.addEventListener('lostpointercapture', lostCapture)
    try { element.setPointerCapture(event.pointerId) }
    catch { cancel(); return }
    drag.timer = window.setTimeout(() => {
      drag.timer = undefined
      if (session !== drag || !current(drag)) { cancel(); return }
      drag.ready = true
      update(drag)
      drag.frame = window.requestAnimationFrame(frame)
    }, SHEET_TAB_LONG_PRESS_DELAY)
  }
  return { start, refresh, cancel, dispose: () => { disposed = true; cancel() } }
}
