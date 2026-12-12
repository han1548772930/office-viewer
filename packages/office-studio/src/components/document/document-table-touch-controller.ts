import type { DocumentModel } from '../../domain/model'
import type { DocumentLayout } from '../../features/document/layout/document-layout'
import { documentTableTouchCaret } from '../../features/document/layout/document-table-touch-caret'
import { documentTableDisplayFragments, documentTableTouchKey, documentTableTouchKeyForView, documentTableTouchSelection } from '../../features/document/layout/document-table-touch-slice'
import { documentTableSelectionAtHit, hitTestDocumentTable, type DocumentTableHit } from '../../features/document/layout/document-table-interaction'
import { documentTableCornerAt, documentTableCornerSelection, documentTableInertiaStep, documentTablePan, documentTableTapAction,
  type TableCellTap, type TableCorner } from '../../features/document/layout/document-table-touch'
import { collapsedSelection, type DocumentSelection } from '../../features/document/model/document-model'
import { documentUsesTraditionalPagination } from '../../features/document/model/document-paragraph-pagination'
import { sameDocumentTableViewSelection } from '../../features/document/model/document-table-selection'
import { permissionTargetsForBlock, permissionTargetsForSelection, resolveDocumentPermission,
  type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import type { DocumentViewport } from '../../features/document/rendering/document-scene'

interface TableTouchHost {
  element(): HTMLElement | undefined | null
  enabled(): boolean
  model(): DocumentModel
  layout(): DocumentLayout
  origin(): Point
  viewport(): DocumentViewport
  permission(): DocumentPermissionContext
  selection(): DocumentSelection
  publish(selection: DocumentSelection, editing: boolean): void
  focusedTable(): string | undefined
  setFocusedTable(id?: string, key?: string): void
  syncScroll(): void
}

type Point = { x: number; y: number }
interface Gesture {
  model: DocumentModel
  pointer: number
  initial: DocumentSelection
  tableId: string
  key: string
  corner?: TableCorner
  hit?: DocumentTableHit
  point: Point
  pan: ReturnType<typeof documentTablePan>
}

/** Per-viewport interaction state. No timers, selection or inertia are shared
 * between editors. A touch only becomes an edit/selection on pointerup. */
export function createDocumentTableTouchController(host: TableTouchHost) {
  let gesture: Gesture | undefined, last: TableCellTap | undefined, animation: number | undefined
  let published: DocumentSelection | undefined, focusedKey: string | undefined

  function stopInertia() {
    if (animation !== undefined) cancelAnimationFrame(animation)
    animation = undefined
  }
  function release() {
    const pointer = gesture?.pointer, element = host.element()
    gesture = undefined
    if (pointer !== undefined && element?.hasPointerCapture(pointer)) element.releasePointerCapture(pointer)
  }
  function cancel(clearFocus = false) {
    release()
    stopInertia()
    last = undefined
    if (clearFocus) {
      published = undefined
      focusedKey = undefined
      host.setFocusedTable(undefined)
    }
  }
  function scroll(delta: Point) {
    const element = host.element()
    if (!element) return
    if (delta.x) element.scrollLeft += delta.x
    if (delta.y) element.scrollTop += delta.y
    host.syncScroll()
  }
  function coast(initial: Point) {
    let velocity = initial, previous: number | undefined
    function tick(now: number) {
      animation = undefined
      if (!host.enabled() || !host.element()) return
      if (previous !== undefined) {
        const delta = documentTableInertiaStep(velocity, now - previous)
        scroll(delta)
        if (!delta.next) return
        velocity = delta.next
      }
      previous = now
      animation = requestAnimationFrame(tick)
    }
    animation = requestAnimationFrame(tick)
  }
  function allowed(model: DocumentModel, id: string, selection?: DocumentSelection) {
    const context = host.permission(), rules = model.permissionRules ?? []
    const targets = selection ? permissionTargetsForSelection(model, selection) : permissionTargetsForBlock(model, id)
    return resolveDocumentPermission(rules, context, 'view', targets).allowed
      && (!!selection?.tableSelection || resolveDocumentPermission(rules, context, 'edit', targets).allowed)
  }
  function publish(selection: DocumentSelection, key: string, editing = false) {
    published = selection
    focusedKey = selection.tableSelection ? key : undefined
    host.setFocusedTable(selection.tableSelection?.tableId, focusedKey)
    host.publish(selection, editing)
  }
  function begin(event: PointerEvent, point: Point, hit?: DocumentTableHit) {
    const element = host.element()
    if (!element || event.pointerType !== 'touch' || !host.enabled()) return false
    const initial = host.selection(), view = initial.tableSelection, model = host.model()
    const viewport = host.viewport(), scale = viewport.zoom / 100, layout = host.layout()
    const origin = host.origin()
    if (view && view.tableId === host.focusedTable()) {
      const rebound = documentTableTouchKeyForView(layout.tableFragments ?? [], view, focusedKey)
      if (rebound && rebound !== focusedKey) {
        focusedKey = rebound
        host.setFocusedTable(view.tableId, rebound)
      }
    }
    const corner = view && focusedKey && view.tableId === host.focusedTable() && documentTableCornerAt(
      documentTableDisplayFragments(layout.tableFragments ?? [], focusedKey, view), view,
      { x: -origin.x / scale, y: -origin.y / scale, width: viewport.width / scale, height: viewport.height / scale }, point, scale, layout.pages)
    const tableId = corner ? view?.tableId : hit?.fragment.tableId
    const key = corner ? focusedKey : hit && documentTableTouchKey(hit.fragment)
    if (!tableId || !key || !allowed(model, tableId)) { cancel(true); return false }
    const start = { x: event.clientX, y: event.clientY }
    event.preventDefault()
    try { element.setPointerCapture(event.pointerId) } catch {
      // A detached viewport must not publish a selection on a later pointerup.
      cancel(true)
      return true
    }
    gesture = { model, pointer: event.pointerId, initial, tableId, key, corner: corner || undefined, point,
      hit: hit && documentTableTouchKey(hit.fragment) === key ? hit : undefined,
      pan: documentTablePan(start, performance.now(), documentUsesTraditionalPagination(model)) }
    return true
  }
  function move(event: PointerEvent, coordinates: () => Point | undefined) {
    const current = gesture, element = host.element()
    if (!current || current.pointer !== event.pointerId) return false
    event.preventDefault()
    if (!element || !host.enabled() || current.model !== host.model()) { cancel(true); return true }
    const delta = current.pan.move({ x: event.clientX, y: event.clientY }, performance.now())
    if (!delta) return true
    last = undefined
    if (!current.corner) { scroll(delta); return true }
    const point = coordinates()
    const hit = point && hitTestDocumentTable(host.layout(), point.x, point.y)
    if (!hit || hit.fragment.tableId !== current.tableId) return true
    const selection = documentTableCornerSelection(current.model, current.initial, current.corner, hit, current.key)
    if (selection && !sameDocumentTableViewSelection(selection.tableSelection, (published ?? host.selection()).tableSelection)
      && allowed(current.model, current.tableId, selection)) publish(selection, current.key)
    return true
  }
  function end(event: PointerEvent) {
    const current = gesture
    if (!current || current.pointer !== event.pointerId) return false
    release()
    const { model, tableId, key, pan, hit, point, initial } = current
    if (event.type !== 'pointerup' || !host.enabled() || model !== host.model() || !allowed(model, tableId)) {
      last = undefined
      return true
    }
    const time = performance.now()
    if (pan.moved) {
      const velocity = !current.corner && pan.velocity(time)
      if (velocity) coast(velocity)
      return true
    }
    if (!hit?.cell.cellId) { last = undefined; return true }
    const layout = host.layout(), live = hitTestDocumentTable(layout, point.x, point.y)
    if (live?.cell.cellId !== hit.cell.cellId || documentTableTouchKey(live.fragment) !== key
      || live.fragment.repeatedHeader !== hit.fragment.repeatedHeader || live.cell.row !== hit.cell.row || live.cell.columnIndex !== hit.cell.columnIndex) {
      last = undefined
      return true
    }
    const tap = { tableId, cellId: hit.cell.cellId, row: live.cell.row, column: live.cell.columnIndex, time }
    const action = documentTableTapAction(host.focusedTable(), last, tap)
    last = undefined
    if (action === 'edit') {
      const caret = documentTableTouchCaret(layout, live, point)
      if (caret) {
        const selection = collapsedSelection(caret)
        if (allowed(model, tableId, selection)) publish(selection, key, true)
        return true
      }
      // A replica or object-only cell still owns this structural tap. Do not
      // focus another page or manufacture a paragraph to satisfy the gesture.
    }
    const selection = action === 'table' ? documentTableTouchSelection(model, layout.tableFragments ?? [], key, initial)
      : documentTableSelectionAtHit(model, live, initial)
    if (selection && allowed(model, tableId, selection)) {
      if (action === 'cell') last = tap
      publish(selection, key)
    }
    return true
  }
  return {
    begin, move, end, cancel, stopInertia,
    get pending() { return !!gesture },
    selectionChanged() {
      const view = host.selection().tableSelection
      if (published?.tableSelection && sameDocumentTableViewSelection(view, published.tableSelection)) return
      if (published && !published.tableSelection && !view) published = undefined
      if (gesture || published || host.focusedTable()) cancel(true)
    },
  }
}
