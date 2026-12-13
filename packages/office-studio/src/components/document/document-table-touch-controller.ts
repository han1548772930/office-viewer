import type { DocumentModel } from '../../domain/model'
import type { DocumentLayout } from '../../features/document/layout/document-layout'
import { documentTableTouchCaret } from '../../features/document/layout/document-table-touch-caret'
import { documentTableDisplayFragments, documentTableTouchKey, documentTableRebindTouch, documentTableTouchKeys, documentTableTouchSelection } from '../../features/document/layout/document-table-touch-slice'
import { hitTestDocumentTableTouch } from '../../features/document/layout/document-table-touch-hit'
import { documentTableSelectionAtHit, type DocumentTableHit } from '../../features/document/layout/document-table-interaction'
import { documentTableCornerAt, documentTableCornerSelection, documentTableInertiaStep, documentTablePan, documentTableTapAction,
  type TableCellTap, type TableCorner } from '../../features/document/layout/document-table-touch'
import { collapsedSelection, type DocumentSelection } from '../../features/document/model/document-model'
import { documentUsesTraditionalPagination } from '../../features/document/model/document-paragraph-pagination'
import { rebaseDocumentTableViewSelection, sameDocumentTableViewSelection } from '../../features/document/model/document-table-selection'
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
  windowAt?(point: Point): { tableId: string; key: string } | undefined
  selection(): DocumentSelection
  publish(selection: DocumentSelection, editing: boolean): void
  unresolved(selection: DocumentSelection): void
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
  inset?: boolean
  corner?: TableCorner
  hit?: DocumentTableHit
  point: Point
  pan: ReturnType<typeof documentTablePan>
}

/** Per-viewport interaction state. No timers, selection or inertia are shared
 * between editors. A touch only becomes an edit/selection on pointerup. */
export function createDocumentTableTouchController(host: TableTouchHost) {
  let gesture: Gesture | undefined, last: TableCellTap | undefined, animation: number | undefined
  let published: DocumentSelection | undefined, publishedModel: DocumentModel | undefined, focusedKey: string | undefined
  let clearedTable: { model: DocumentModel; id: string } | undefined
  let sliceOrdinal = -1, lastPoint: Point | undefined, tapModel: DocumentModel | undefined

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
    tapModel = undefined
    if (clearFocus) {
      clearedTable = undefined
      published = undefined
      publishedModel = undefined
      focusedKey = undefined
      sliceOrdinal = -1
      lastPoint = undefined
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
    const table = permissionTargetsForBlock(model, id)
    if (!resolveDocumentPermission(rules, context, 'view', table).allowed
      || !resolveDocumentPermission(rules, context, 'edit', table).allowed) return false
    if (!selection) return true
    const targets = permissionTargetsForSelection(model, selection)
    return resolveDocumentPermission(rules, context, 'view', targets).allowed
      && (!!selection?.tableSelection || resolveDocumentPermission(rules, context, 'edit', targets).allowed)
  }
  function publish(selection: DocumentSelection, key: string, editing = false) {
    clearedTable = undefined
    published = selection
    publishedModel = selection.tableSelection ? host.model() : undefined
    focusedKey = selection.tableSelection ? key : undefined
    sliceOrdinal = selection.tableSelection ? documentTableTouchKeys(host.layout().tableFragments ?? [], selection.tableSelection.tableId).indexOf(key) : -1
    host.setFocusedTable(selection.tableSelection?.tableId, focusedKey)
    host.publish(selection, editing)
  }
  // A structural command strips stale page affinity and rebases surviving
  // owners. Accept that exact result only, never infer a new logical range
  // from a replacement layout or override an explicit external selection.
  function selectionChanged() {
    const selection = host.selection(), view = selection.tableSelection, previous = published?.tableSelection
    const model = host.model()
    if (clearedTable && (clearedTable.model !== model || view)) clearedTable = undefined
    if (previous && view && focusedKey && view.tableId === host.focusedTable() && publishedModel?.id === model.id) {
      if (publishedModel === model && sameDocumentTableViewSelection(view, previous)) return
      if (publishedModel && publishedModel !== model && (view.pageAffinity === undefined || view.pageAffinity === previous.pageAffinity)) {
        const rebased = rebaseDocumentTableViewSelection(publishedModel, model, previous, view.pageAffinity === undefined)
        if (sameDocumentTableViewSelection(view, rebased) && allowed(model, view.tableId) && allowed(model, view.tableId, selection)) {
          cancel()
          published = selection
          publishedModel = model
          return
        }
      }
    }
    if (published && !previous && !view) published = undefined
    if (gesture || published || host.focusedTable()) cancel(true)
  }
  function layoutChanged() {
    if (gesture || tapModel && tapModel !== host.model()) cancel()
    const current = host.selection(), view = current.tableSelection
    if (!host.enabled() || !focusedKey || !view || view.tableId !== host.focusedTable()
      || !sameDocumentTableViewSelection(published?.tableSelection, view)) return
    const active = documentTableRebindTouch(host.layout().tableFragments ?? [], view.tableId, sliceOrdinal,
      lastPoint, host.viewport().zoom / 100)
    if (!active || !allowed(host.model(), view.tableId) || !allowed(host.model(), view.tableId, current)) { cancel(true); return }
    const key = documentTableTouchKey(active)
    if (key === focusedKey && active.page === view.pageAffinity) return
    last = undefined
    if (active.page === view.pageAffinity) {
      focusedKey = key
      sliceOrdinal = documentTableTouchKeys(host.layout().tableFragments ?? [], view.tableId).indexOf(key)
      host.setFocusedTable(view.tableId, key)
      return
    }
    publish({ tableSelection: { ...view, pageAffinity: active.page },
      anchor: { ...current.anchor, pageAffinity: active.page }, focus: { ...current.focus, pageAffinity: active.page } }, key)
  }
  function begin(event: PointerEvent, point: Point, hit?: DocumentTableHit) {
    const element = host.element()
    if (!element || event.pointerType !== 'touch' || !host.enabled()) return false
    stopInertia()
    if (gesture || event.isPrimary === false) { cancel(); return true }
    const initial = host.selection(), view = initial.tableSelection, model = host.model()
    if (tapModel !== model) last = undefined
    const viewport = host.viewport(), scale = viewport.zoom / 100, layout = host.layout()
    const origin = host.origin()
    const corner = view && focusedKey && view.tableId === host.focusedTable() && documentTableCornerAt(
      documentTableDisplayFragments(layout.tableFragments ?? [], focusedKey, view), view,
      { x: -origin.x / scale, y: -origin.y / scale, width: viewport.width / scale, height: viewport.height / scale }, point, scale, layout.pages)
    const region = corner ? undefined : host.windowAt?.(point)
    const tableId = corner ? view?.tableId : region?.tableId ?? hit?.fragment.tableId
    const key = corner ? focusedKey : region?.key ?? (hit && documentTableTouchKey(hit.fragment))
    if (!tableId || !key || !allowed(model, tableId)) { cancel(true); return false }
    const owner = hit && documentTableTouchKey(hit.fragment) === key ? hit : hitTestDocumentTableTouch(layout, point, key)
    const start = { x: event.clientX, y: event.clientY }
    event.preventDefault()
    try { element.setPointerCapture(event.pointerId) } catch {
      // A detached viewport must not publish a selection on a later pointerup.
      cancel(true)
      return true
    }
    lastPoint = point
    gesture = { model, pointer: event.pointerId, initial, tableId, key, inset: !!region && !owner, corner: corner || undefined, point,
      hit: owner,
      pan: documentTablePan(start, performance.now(), documentUsesTraditionalPagination(model)) }
    return true
  }
  function move(event: PointerEvent, coordinates: () => Point | undefined) {
    const current = gesture, element = host.element()
    if (!current || current.pointer !== event.pointerId) return false
    event.preventDefault()
    if (!element || !host.enabled() || current.model !== host.model() || !allowed(current.model, current.tableId)) { cancel(true); return true }
    const delta = current.pan.move({ x: event.clientX, y: event.clientY }, performance.now())
    if (!delta) return true
    last = undefined
    if (!current.corner) { scroll(delta); return true }
    const point = coordinates()
    const hit = point && hitTestDocumentTableTouch(host.layout(), point, current.key)
    if (!hit || hit.fragment.tableId !== current.tableId) return true
    lastPoint = point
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
    if (!host.enabled() || model !== host.model() || !allowed(model, tableId)) { cancel(true); return true }
    if (event.type !== 'pointerup') {
      last = undefined
      return true
    }
    const time = performance.now()
    if (pan.moved) {
      const velocity = !current.corner && pan.velocity(time)
      if (velocity) coast(velocity)
      return true
    }
    const layout = host.layout(), region = current.corner ? undefined : host.windowAt?.(point)
    const live = hitTestDocumentTableTouch(layout, point, current.corner ? key : region?.key)
    if (region && region.key !== key) { last = undefined; return true }
    const focused = host.focusedTable() ?? (clearedTable?.model === model ? clearedTable.id : undefined)
    if (current.inset) {
      if (live || region?.key !== key) { last = undefined; return true }
      if (focused === tableId) return true
      last = undefined
      tapModel = undefined
      const selection = documentTableTouchSelection(model, layout.tableFragments ?? [], key, initial)
      if (selection && allowed(model, tableId, selection)) publish(selection, key)
      return true
    }
    // A handle can capture just outside the grid. A stationary tap there has
    // no owner and leaves the original cell tap and its timestamp intact.
    if (current.corner && !hit && !live && focused === tableId && focusedKey === key) return true
    if (!hit?.cell.cellId) { last = undefined; return true }
    if (live?.cell.cellId !== hit.cell.cellId || documentTableTouchKey(live.fragment) !== key
      || live.fragment.repeatedHeader !== hit.fragment.repeatedHeader || live.cell.row !== hit.cell.row || live.cell.columnIndex !== hit.cell.columnIndex) {
      last = undefined
      return true
    }
    const tap = { tableId, cellId: hit.cell.cellId, row: live.cell.row, column: live.cell.columnIndex, time }
    const action = documentTableTapAction(focused, last, tap)
    last = undefined
    tapModel = undefined
    if (action === 'edit') {
      const caret = documentTableTouchCaret(layout, live, point, true)
      if (caret) {
        const selection = collapsedSelection(caret)
        if (allowed(model, tableId, selection)) publish(selection, key, true)
        return true
      }
      // A failed manual cursor lookup consumes this tap. Retain only the
      // mobile table identity so a subsequent tap can start a fresh Cell.
      cancel(true)
      clearedTable = { model, id: tableId }
      host.unresolved(initial)
      return true
    }
    const selection = action === 'table' ? documentTableTouchSelection(model, layout.tableFragments ?? [], key, initial)
      : documentTableSelectionAtHit(model, live, initial)
    if (selection && allowed(model, tableId, selection)) {
      if (action === 'cell') { last = tap; tapModel = model }
      publish(selection, key)
    }
    return true
  }
  return {
    begin, move, end, cancel, stopInertia, coast, layoutChanged,
    get pending() { return !!gesture },
    selectionChanged,
  }
}
