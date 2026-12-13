import type { DocumentModel } from '../../../domain/model'
import { sameDocumentNoteTableFocus, type DocumentInputSession, type DocumentNoteTableFocus } from '../model/document-input-session'
import type { DocumentTableViewSelection } from '../model/document-model'
import type { DocumentLayout, LayoutRect } from '../layout/document-layout-types'
import { documentTableViewAtHit, documentTableViewBetweenHits, hitTestDocumentTable, type DocumentTableHit } from '../layout/document-table-interaction'
import { documentTableCornerAt, documentTableCornerRange, documentTablePan, documentTableTapAction,
  type TableCellTap, type TableCorner } from '../layout/document-table-touch'
import { documentTableRebindTouch, documentTableTouchKeys, documentTableDisplayFragments, documentTableSliceView, documentTableTouchKey, documentTableTouchSlice,
  documentTableTouchView } from '../layout/document-table-touch-slice'
import { hitTestDocumentTableTouch } from '../layout/document-table-touch-hit'
import { documentUsesTraditionalPagination } from '../model/document-paragraph-pagination'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { documentModelForBlockHost } from '../services/document-block-host'
import { permissionTargetsForTableView, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentNotePermissionTargets } from '../permissions/document-note-permissions'
import { documentNoteTablePosition } from './document-note-navigation'

type Point = Pick<LayoutRect, 'x' | 'y'>
type Host = DocumentNoteTableFocus['host']
interface TouchEnvironment {
  source: DocumentModel
  layout: DocumentLayout
  host: Host
  user: DocumentPermissionContext
  session?: DocumentInputSession
  scale: number
}
interface Capture extends TouchEnvironment {
  pointer: number
  key: string
  start: Point
  view: DocumentTableViewSelection
  endpoint?: { point: Point; hit: DocumentTableHit }
  hit?: DocumentTableHit
  corner?: TableCorner
  initial?: DocumentTableViewSelection
  pan: ReturnType<typeof documentTablePan>
}

function editable(env: TouchEnvironment, view: DocumentTableViewSelection) {
  const { source, host, user } = env
  if (!documentNoteTablePosition(source, host, user, view)) return false
  return resolveDocumentPermission(source.permissionRules ?? [], user, 'edit', [
    ...documentNotePermissionTargets(source, host.noteKind, host.noteId),
    ...permissionTargetsForTableView(documentModelForBlockHost(source, host), view),
  ]).allowed
}

/** Capture the active structural view, including the generation. Returning to
 * exactly the same row after blur must not revive a previous pointer. */
export function captureNoteHeaderGesture(env: TouchEnvironment, focus: DocumentNoteTableFocus, requireSession: boolean) {
  const { source, scale, session, user } = env
  const view = focus.tableSelection
  const snapshot = { host: { ...focus.host }, tableSelection: { ...view, range: { ...view.range } } }
  const revision = session?.modelRevision, generation = session?.generation, userId = user.userId
  function current(next: TouchEnvironment, active?: DocumentNoteTableFocus) {
    const state = next.session
    return next.source === source && next.scale === scale && next.user.userId === userId
      && sameDocumentBlockHost(next.host, snapshot.host) && sameDocumentNoteTableFocus(active, snapshot)
      && (state ? !state.valid && !state.noteObject && !state.noteFocusCleared && sameDocumentNoteTableFocus(state.noteTable, snapshot)
        && state.modelRevision === revision && state.generation === generation : !requireSession && !session)
  }
  if (!current(env, focus) || !editable(env, snapshot.tableSelection)) return
  return current
}

function snapshotHit(hit: DocumentTableHit): DocumentTableHit {
  const { cell, fragment } = hit
  return { cell: { ...cell }, fragment: { ...fragment, host: fragment.host && { ...fragment.host } } }
}

function sameHit(hit?: DocumentTableHit, next?: DocumentTableHit) {
  return !!hit?.cell.cellId && !!next && next.cell.cellId === hit.cell.cellId && next.cell.row === hit.cell.row
    && next.cell.columnIndex === hit.cell.columnIndex && (next.cell.rowSpan ?? 1) === (hit.cell.rowSpan ?? 1)
    && (next.cell.colSpan ?? 1) === (hit.cell.colSpan ?? 1) && documentTableTouchKey(next.fragment) === documentTableTouchKey(hit.fragment)
    && !!next.fragment.repeatedHeader === !!hit.fragment.repeatedHeader
}

/** Keep portal events tied to their rendered owner. Table ids (and even
 * slice keys) alone can recur after a note switch or a blur/refocus. */
export function documentNoteTableOverlayKey(focus: DocumentNoteTableFocus, user: DocumentPermissionContext,
  session?: DocumentInputSession, mobileSlice?: string, desktopSlice?: string) {
  const { host, tableSelection: view } = focus, range = view.range
  return JSON.stringify([user.documentId, user.userId, host.noteKind, host.noteId, view.tableId, view.kind,
    range.startRow, range.startColumn, range.endRow, range.endColumn, view.pageAffinity,
    mobileSlice, desktopSlice, session?.generation, session?.modelRevision])
}

/** A compact drawer must track the selected note slice, even when the last
 * text caret is in another table. Without a key accept only one physical match. */
export function documentNoteTablePanelSlice(layout: DocumentLayout, focus: DocumentNoteTableFocus, key?: string) {
  const view = focus.tableSelection
  const candidates = (layout.tableFragments ?? []).filter(strip => strip.tableId === view.tableId
    && sameDocumentBlockHost(strip.host, focus.host) && (view.pageAffinity === undefined || strip.page === view.pageAffinity))
  const keys = key ? [key] : documentTableTouchKeys(candidates, view.tableId)
  let selected: DocumentTableHit['fragment'] | undefined
  for (const candidate of keys) {
    const [slice] = documentTableDisplayFragments(candidates, candidate, view)
    if (!slice) continue
    if (selected) return undefined
    selected = slice
  }
  return selected
}

/** Keep the authored range and any explicit page constraint through a layout refresh. */
export function rebindNoteTableSlice(previous: DocumentLayout, layout: DocumentLayout, focus: DocumentNoteTableFocus,
  key: string, point?: Point, scale = 1): string | undefined {
  const { tableId, pageAffinity } = focus.tableSelection
  const owned = (source: DocumentLayout) => (source.tableFragments ?? []).filter(strip => strip.tableId === tableId
    && sameDocumentBlockHost(strip.host, focus.host) && (pageAffinity === undefined || strip.page === pageAffinity))
  const before = owned(previous), after = owned(layout)
  const ordinal = documentTableTouchKeys(before, tableId).indexOf(key)
  const strip = documentTableTouchSlice(after, key) ?? (ordinal >= 0 ? documentTableRebindTouch(after, tableId, ordinal, point, scale) : undefined)
  return strip && documentTableTouchKey(strip)
}

/** This branch has no text endpoint. It only publishes a logical grid view. */
export function createNoteTableTouch() {
  let capture: Capture | undefined
  let last: (TableCellTap & { host: Host; source: DocumentModel; user: string }) | undefined
  function reset() { capture = undefined; last = undefined }
  function begin(env: TouchEnvironment, pointer: number, client: Point, start: Point, time: number,
    active?: DocumentNoteTableFocus, activeKey?: string, viewport?: LayoutRect, cornerOnly = false) {
    const { layout, host, source, scale } = env
    if (capture) { reset(); return false }
    const initial = active && sameDocumentBlockHost(active.host, host) ? active.tableSelection : undefined
    const corner = initial && activeKey && viewport ? documentTableCornerAt(
      documentTableDisplayFragments(layout.tableFragments ?? [], activeKey, initial), initial, viewport, start, scale, layout.pages) : undefined
    if (cornerOnly && !corner) return false
    const hit = hitTestDocumentTableTouch(layout, start, corner ? activeKey : undefined)
    const key = corner ? activeKey : hit && documentTableTouchKey(hit.fragment)
    const view = corner ? initial : hit && documentTableViewAtHit(hit)
    if (!key || !view || !editable(env, view)) { last = undefined; return false }
    capture = { ...env, host: { ...host }, user: { ...env.user }, session: env.session && { ...env.session }, pointer, key,
      hit: hit && snapshotHit(hit), view, initial, corner, start: { ...start }, pan: documentTablePan(client, time, documentUsesTraditionalPagination(source)) }
    return true
  }
  function current(env: TouchEnvironment) {
    return capture && env.source === capture.source && sameDocumentBlockHost(env.host, capture.host)
      && env.user.documentId === capture.user.documentId && env.user.userId === capture.user.userId && env.scale === capture.scale
      && env.session?.generation === capture.session?.generation && env.session?.modelRevision === capture.session?.modelRevision
  }
  function move(env: TouchEnvironment, client: Point, point: Point | undefined, time: number) {
    if (!capture || !current(env)) { reset(); return }
    const scroll = capture.pan.move(client, time)
    if (!scroll) return
    last = undefined
    if (!capture.corner || !capture.initial) return { scroll }
    const hit = point && hitTestDocumentTableTouch(env.layout, point, capture.key)
    const range = hit && documentTableCornerRange(capture.initial, capture.corner, hit, capture.key)
    const view = hit && range && documentTableTouchView(documentModelForBlockHost(env.source, env.host), hit.fragment, range)
    if (point && hit && view) {
      capture.endpoint = { point: { ...point }, hit: snapshotHit(hit) }
      return { preview: view }
    }
  }
  function end(env: TouchEnvironment, focused: string | undefined, time: number, preview?: DocumentTableViewSelection):
    { view?: DocumentTableViewSelection; velocity?: Point; unresolved?: true; key: string } | undefined {
    if (!capture || !current(env)) { reset(); return }
    const { key, pan, hit, corner, start, view, initial, endpoint } = capture
    capture = undefined
    const { source, host, user } = env
    const slice = documentTableTouchSlice(env.layout.tableFragments ?? [], key)
    if (!slice || !sameDocumentBlockHost(slice.host, host) || !editable(env, view)) { reset(); return }
    const scoped = documentModelForBlockHost(source, host)
    if (pan.moved) {
      if (!corner) return { key, velocity: pan.velocity(time) }
      if (!initial || !endpoint || !preview || focused !== initial.tableId) return
      const current = hitTestDocumentTableTouch(env.layout, endpoint.point, key)
      if (!current || !sameHit(endpoint.hit, current)) return
      const range = documentTableCornerRange(initial, corner, current, key)
      const next = range && documentTableTouchView(scoped, current.fragment, range)
      if (!next || !sameDocumentNoteTableFocus({ host, tableSelection: next }, { host, tableSelection: preview }) || !editable(env, next)) return
      return { key, view: next }
    }
    const live = hitTestDocumentTableTouch(env.layout, start, key)
    if (!live || !sameHit(hit, live)) { last = undefined; return }
    const tap = { tableId: live.fragment.tableId, cellId: live.cell.cellId!, row: live.cell.row, column: live.cell.columnIndex, time }
    const prior = last && last.source === source && last.user === user.userId && sameDocumentBlockHost(last.host, host) ? last : undefined
    const action = documentTableTapAction(focused, prior, tap)
    last = undefined
    if (action === 'edit') return { key, unresolved: true }
    if (action === 'table') {
      const next = documentTableSliceView(scoped, slice)
      return next && editable(env, next) ? { key, view: next } : undefined
    }
    last = { ...tap, host, source, user: user.userId }
    return { key, view: documentTableViewAtHit(live) }
  }
  return { begin, move, end, reset, get pointer() { return capture?.pointer }, get host() { return capture?.host } }
}

/** Keep the original physical cell through pointer capture. The endpoint may
 * move to a different page of the same table, including a repeat strip. */
export function createNoteTableDrag(env: TouchEnvironment, pointer: number, start: Point, initial: DocumentTableHit) {
  const anchor = snapshotHit(initial), origin = { ...start }, host = { ...env.host }
  const { source, scale } = env, { documentId, userId } = env.user
  const generation = env.session?.generation, revision = env.session?.modelRevision
  const focus = { host, tableSelection: documentTableViewAtHit(anchor) }
  let endpoint: DocumentTableHit | undefined
  function current(next: TouchEnvironment, selected?: DocumentNoteTableFocus) {
    if (next.source !== source || scale !== next.scale || !sameDocumentBlockHost(host, next.host)
      || next.user.documentId !== documentId || next.user.userId !== userId
      || next.session?.generation !== generation || next.session?.modelRevision !== revision
      || next.session && !sameDocumentNoteTableFocus(next.session.noteTable, focus)
      || !sameDocumentNoteTableFocus(selected, focus) || !sameDocumentBlockHost(anchor.fragment.host, host)) return false
    return sameHit(anchor, hitTestDocumentTable(next.layout, origin.x, origin.y))
      && !!documentNoteTablePosition(source, host, next.user, focus.tableSelection)
  }
  function range(next: TouchEnvironment, point: Point, finish: boolean) {
    const hit = hitTestDocumentTable(next.layout, point.x, point.y)
    if (finish && !sameHit(endpoint, hit)) return
    endpoint = undefined
    if (!hit || sameHit(anchor, hit) || !sameDocumentBlockHost(host, hit.fragment.host)
      || hit.fragment.tableId !== anchor.fragment.tableId) return
    const scoped = documentModelForBlockHost(source, host)
    try {
      const candidate = documentTableViewBetweenHits(scoped, anchor, hit)
      const selection = candidate && documentNoteTablePosition(source, host, next.user, candidate)
      if (!selection) return
      endpoint = snapshotHit(hit)
      return { view: selection.tableSelection, key: documentTableTouchKey(hit.fragment) }
    } catch (error) {
      if (!(error instanceof RangeError || error instanceof TypeError)) throw error
    }
  }
  return { host, pointer, current, range }
}
