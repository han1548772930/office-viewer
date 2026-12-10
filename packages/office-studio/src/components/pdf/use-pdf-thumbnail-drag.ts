import { onScopeDispose, shallowRef, watch } from 'vue'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { dropPdfPageSelection } from '../../features/pdf/pdf-page-selection.ts'
import { pdfThumbnailDropAt, pdfThumbnailEdgeDelta, pdfThumbnailFinalIndex, type PdfThumbnailDrop } from '../../features/pdf/pdf-thumbnail-drag.ts'
import { bindPdfPointerLifetime, type PdfPointerLifetime } from './pdf-pointer-lifetime.ts'

const DRAG_TYPE = 'application/x-office-studio-pdf-page'

export interface PdfThumbnailDragContext { selection?: ReadonlySet<string>; owner: unknown; revision: number; pages: readonly PdfPage[]; enabled: boolean }

export function usePdfThumbnailDrag(options: {
  context: () => PdfThumbnailDragContext
  valid: (context: PdfThumbnailDragContext) => boolean
  element: () => HTMLElement | undefined
  rowHeight: number
  canMove: (id: string) => boolean
  scrolled: () => void
  moveGroup?: (order: readonly string[]) => void
  move: (id: string, finalIndex: number) => void
}) {
  const dragId = shallowRef(''), drop = shallowRef<PdfThumbnailDrop>()
  interface Drag {
    context: PdfThumbnailDragContext; element: HTMLElement; window: Window; source: number
    lifetime: PdfPointerLifetime; release: () => void; x?: number; y?: number; frame?: number; time?: number
  }
  let drag: Drag | undefined

  function valid(owner: Drag): boolean {
    const next = options.context()
    try {
      return drag === owner && next.enabled && next.owner === owner.context.owner && next.revision === owner.context.revision
        && next.selection === owner.context.selection && next.pages === owner.context.pages && options.element() === owner.element && owner.lifetime.current()
        && options.valid(owner.context) && options.canMove(dragId.value) && next.pages[owner.source]?.id === dragId.value
    } catch { return false }
  }

  function stopFrame(owner: Drag): void {
    if (owner.frame !== undefined) owner.window.cancelAnimationFrame(owner.frame)
    owner.frame = owner.time = undefined
  }

  function cancel(): void {
    const before = drag
    drag = undefined
    dragId.value = ''
    drop.value = undefined
    if (before) { stopFrame(before); before.release() }
  }

  function start(event: DragEvent, id: string): void {
    cancel()
    const context = options.context(), element = options.element(), window = element?.ownerDocument.defaultView
    const source = context.pages.findIndex(page => page.id === id)
    if (!context.enabled || !element || !window || source < 0 || !event.dataTransfer || !options.canMove(id) || !options.valid(context)) { event.preventDefault(); return }
    const lifetime = bindPdfPointerLifetime(element, cancel)
    if (!lifetime.current()) { lifetime.release(); event.preventDefault(); return }
    const document = element.ownerDocument
    const release = () => {
      lifetime.release()
      document.removeEventListener('dragend', cancel)
      document.removeEventListener('drop', cancel)
    }
    drag = { context, element, window, source, lifetime, release }
    dragId.value = id
    document.addEventListener('dragend', cancel)
    document.addEventListener('drop', cancel)
    try { event.dataTransfer.effectAllowed = 'move'; event.dataTransfer.setData(DRAG_TYPE, id) }
    catch { cancel(); event.preventDefault() }
  }

  function geometry(owner: Drag, x: number | undefined, y: number | undefined): { offset: number; height: number } | undefined {
    if (x === undefined || y === undefined || !Number.isFinite(x) || !Number.isFinite(y)) return
    const element = owner.element, rect = element.getBoundingClientRect()
    if (![rect.left, rect.top, rect.width, rect.height].every(Number.isFinite) || rect.width <= 0 || rect.height <= 0) return
    const scaleX = element.offsetWidth > 0 ? rect.width / element.offsetWidth : 1
    const scaleY = element.offsetHeight > 0 ? rect.height / element.offsetHeight : 1
    const left = rect.left + element.clientLeft * scaleX, top = rect.top + element.clientTop * scaleY
    const width = element.clientWidth * scaleX, height = element.clientHeight * scaleY
    if (x < left || x > left + width || y < top || y > top + height || width <= 0 || height <= 0) return
    return { offset: (y - top) / scaleY, height: element.clientHeight }
  }

  function marker(owner: Drag, offset: number): PdfThumbnailDrop | undefined {
    const hit = pdfThumbnailDropAt(owner.context.pages.length, options.rowHeight, owner.element.scrollTop, offset)
    const target = hit && owner.context.pages[hit.index]
    return target && owner.context.selection?.has(target.id) ? undefined : hit
  }

  function schedule(owner: Drag): void {
    if (owner.frame === undefined) owner.frame = owner.window.requestAnimationFrame(time => tick(owner, time))
  }

  function tick(owner: Drag, time: number): void {
    owner.frame = undefined
    if (!valid(owner)) { cancel(); return }
    const point = geometry(owner, owner.x, owner.y)
    if (!point) { drop.value = undefined; owner.time = undefined; return }
    const elapsed = owner.time === undefined ? 1 : Math.min(2, Math.max(0, (time - owner.time) / (1000 / 60)))
    owner.time = time
    const delta = pdfThumbnailEdgeDelta(point.offset, point.height) * elapsed
    if (!delta) { owner.time = undefined; return }
    const before = owner.element.scrollTop
    owner.element.scrollTop = Math.max(0, Math.min(owner.element.scrollHeight - owner.element.clientHeight, before + delta))
    if (owner.element.scrollTop !== before) {
      options.scrolled()
      if (!valid(owner)) { cancel(); return }
      drop.value = marker(owner, point.offset)
      schedule(owner)
    } else owner.time = undefined
  }

  function over(event: DragEvent): void {
    const owner = drag
    if (!owner) return
    if (!valid(owner)) { cancel(); return }
    const point = geometry(owner, event.clientX, event.clientY)
    if (!point || !event.dataTransfer) { leave(); return }
    event.preventDefault()
    event.dataTransfer.dropEffect = 'move'
    owner.x = event.clientX; owner.y = event.clientY
    drop.value = marker(owner, point.offset)
    if (pdfThumbnailEdgeDelta(point.offset, point.height)) schedule(owner)
    else stopFrame(owner)
  }

  function leave(event?: DragEvent): void {
    const owner = drag
    if (!owner || event && geometry(owner, event.clientX, event.clientY)) return
    owner.x = owner.y = undefined
    stopFrame(owner)
    drop.value = undefined
  }

  function finish(event: DragEvent): void {
    const owner = drag
    if (!owner) return
    const point = geometry(owner, event.clientX, event.clientY)
    const target = point && valid(owner) ? marker(owner, point.offset) : undefined
    const id = dragId.value
    let accepted = false
    try { accepted = !!target && event.dataTransfer?.getData(DRAG_TYPE) === id } catch { /* Transfer no longer belongs to this drag. */ }
    cancel()
    if (!accepted || !target) return
    event.preventDefault()
    const ids = owner.context.selection
    if (ids && ids.size > 1) {
      const order = dropPdfPageSelection(owner.context.pages, ids, owner.context.pages[target.index]!.id, target.after)
      if (order) options.moveGroup?.(order)
      return
    }
    const index = pdfThumbnailFinalIndex(owner.source, target)
    if (index !== owner.source) options.move(id, index)
  }

  watch(() => ({ context: options.context(), allowed: !dragId.value || options.canMove(dragId.value) }), () => {
    if (drag && !valid(drag)) cancel()
  }, { flush: 'sync' })
  onScopeDispose(cancel)
  return { dragId, drop, start, over, leave, finish, cancel }
}
