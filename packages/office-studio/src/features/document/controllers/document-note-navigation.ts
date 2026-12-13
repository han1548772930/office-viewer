import type { DocumentModel } from '../../../domain/model'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentTableGrid, documentTableWholeRange } from '../model/document-table-grid'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { cloneDocumentSelection, resolveDocumentTableViewSelection } from '../model/document-table-selection'
import { collapsedSelection, orderedSelection, runText, runsForTarget, sameTarget, targetKey, textTargets, tableForBlock, type DocumentTableViewSelection, type DocumentSelection } from '../model/document-model'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentModelForBlockHost } from '../services/document-block-host'
import { documentSupportsNotes } from '../notes/document-note-editing'
import { documentNoteReferenceLocation, documentNoteReferenceRecords } from '../notes/document-note-references'
import type { DocumentNoteKind } from '../notes/document-note-types'

import type { DocumentNoteTableFocus, DocumentNoteObjectFocus } from '../model/document-input-session'
import { documentNoteImageTarget } from '../services/document-note-image-target'
import { documentNotePermissionTargets } from '../permissions/document-note-permissions'
import { permissionTargetsForTableView, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'

/** Resolve only authored block images in a genuinely textless note. A stale
 * explicit ID must never select a different object or another note. */
export function resolveDocumentNoteObjectFocus(model: DocumentModel, focus: DocumentNoteObjectFocus,
  permission: DocumentPermissionContext): DocumentNoteObjectFocus | undefined {
  if (!focus || typeof focus.imageId !== 'string' || !focus.imageId.trim()) return undefined
  return documentNoteObjectPosition(model, focus.host, permission, focus.imageId)
}

export function documentNoteObjectPosition(model: DocumentModel, host: DocumentAuxiliaryBlockHost,
  permission: DocumentPermissionContext, imageId?: string): DocumentNoteObjectFocus | undefined {
  if (!documentSupportsNotes(model) || host?.kind !== 'note' || !['footnote', 'endnote'].includes(host.noteKind)
    || typeof host.noteId !== 'string' || !host.noteId.trim()) return undefined
  const note = (host.noteKind === 'footnote' ? model.footnotes : model.endnotes)?.[host.noteId]
  if (!note || note.id !== host.noteId || !note.content?.blocks?.length) return undefined
  const scoped = documentModelForBlockHost(model, host)
  if (textTargets(scoped).length) return undefined
  if (!resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', documentNotePermissionTargets(model, host.noteKind, host.noteId)).allowed) return undefined
  const target = documentNoteImageTarget(scoped, permission, imageId)
  if (target) return { host: { kind: 'note', noteKind: host.noteKind, noteId: host.noteId }, imageId: target }
}

/** Resolve a textless note without creating the fallback points used by text editing. */
export function documentNoteTablePosition(model: DocumentModel, host: DocumentAuxiliaryBlockHost,
  permission: DocumentPermissionContext, requested?: DocumentTableViewSelection): DocumentNoteTableFocus | undefined {
  if (!documentSupportsNotes(model) || host?.kind !== 'note' || !['footnote', 'endnote'].includes(host.noteKind)
    || typeof host.noteId !== 'string' || !host.noteId.trim()) return
  const note = (host.noteKind === 'footnote' ? model.footnotes : model.endnotes)?.[host.noteId]
  if (!note || note.id !== host.noteId || !note.content?.blocks?.length) return
  try {
    const scoped = documentModelForBlockHost(model, host)
    if (textTargets(scoped).length) return
    let view = requested
    const ids = new Set<string>()
    visitDocumentBlocks(scoped.blocks, block => {
      if (!block.id.trim() || ids.has(block.id)) throw new RangeError('注释块标识不唯一。')
      ids.add(block.id)
      if (view || block.type !== 'table') return
      const table = tableForBlock(block)
      if (table) view = { tableId: block.id, kind: 'table', range: documentTableWholeRange(documentTableGrid(table)) }
    })
    if (!view) return
    const { tableId, kind, range, pageAffinity } = resolveDocumentTableViewSelection(scoped, view)
    const tableSelection = { tableId, kind, range, ...(pageAffinity !== undefined ? { pageAffinity } : {}) }
    if (!resolveDocumentPermission(model.permissionRules ?? [], permission, 'view', [
      ...documentNotePermissionTargets(model, host.noteKind, host.noteId), ...permissionTargetsForTableView(scoped, tableSelection),
    ]).allowed) return
    return { host: { kind: 'note', noteKind: host.noteKind, noteId: host.noteId }, tableSelection }
  } catch (error) {
    if (error instanceof RangeError || error instanceof TypeError) return
    throw error
  }
}

export function resolveDocumentNoteTableFocus(model: DocumentModel, focus: DocumentNoteTableFocus,
  permission: DocumentPermissionContext): DocumentNoteTableFocus | undefined {
  if (!focus?.tableSelection || typeof focus.tableSelection !== 'object' || Array.isArray(focus.tableSelection) || 'imageId' in focus) return
  return documentNoteTablePosition(model, focus.host, permission, focus.tableSelection)
}

export interface DocumentNoteNavigationPosition { selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost }
export interface DocumentNoteNavigationRequest {
  unitId?: string
  noteId?: string
  kind?: DocumentNoteKind
  toReference?: boolean
}

/** Operation navigation requires a live body reference. The inspector can still open detached stories. */
export function resolveDocumentNoteNavigationRequest(model: DocumentModel, params: unknown,
  host?: DocumentAuxiliaryBlockHost): Required<Omit<DocumentNoteNavigationRequest, 'unitId'>> | undefined {
  if (!documentSupportsNotes(model) || params !== undefined && (!params || typeof params !== 'object' || Array.isArray(params))) return undefined
  const { unitId, noteId, kind, toReference } = (params ?? {}) as Record<string, unknown>
  if (unitId !== undefined && (typeof unitId !== 'string' || !unitId || unitId !== model.id)
    || kind !== undefined && kind !== 'footnote' && kind !== 'endnote'
    || toReference !== undefined && typeof toReference !== 'boolean') return undefined
  const active = host?.kind === 'note' ? host : undefined
  const id = noteId === undefined ? active?.noteId : noteId
  if (typeof id !== 'string' || !id || noteId === undefined && kind !== undefined && kind !== active?.noteKind) return undefined
  const expected = kind ?? (noteId === undefined ? active?.noteKind : undefined)
  const matches = documentNoteReferenceRecords(model).filter(item => item.note.id === id && !item.host && item.point
    && (expected === undefined || item.kind === expected))
  if (matches.length !== 1) return undefined
  return { kind: matches[0]!.kind, noteId: id, toReference: typeof toReference === 'boolean' ? toReference : noteId === undefined }
}

interface DocumentNoteNavigationState { body?: DocumentSelection; footnote?: string; endnote?: string }

/** View memory is isolated by document identity and is never part of content history. */
export class DocumentNoteNavigationMemory {
  private readonly positions = new Map<string, DocumentNoteNavigationState>()
  observe(model: DocumentModel, position: DocumentNoteNavigationPosition): void {
    const key = model.id ?? '', previous = this.positions.get(key) ?? {}
    // Returning to the body starts a new traversal for both note kinds.
    if (!position.host) {
      this.positions.set(key, { body: cloneDocumentSelection(position.selection) })
      return
    }
    if (position.host.kind !== 'note') return
    previous[position.host.noteKind] = position.host.noteId
    this.positions.set(key, previous)
  }
  get(model: DocumentModel): Readonly<DocumentNoteNavigationState> { return this.positions.get(model.id ?? '') ?? {} }
  forget(id: string): void { this.positions.delete(id) }
  clear(): void { this.positions.clear() }
}

function bodySelectionExists(model: DocumentModel, selection: DocumentSelection): boolean {
  const targets = textTargets(model)
  return [selection.anchor, selection.focus].every(point => {
    if (!targets.some(target => sameTarget(target, point))) return false
    const text = runText(runsForTarget(model, point))
    return Number.isSafeInteger(point.offset) && point.offset >= 0 && point.offset <= text.length && isDocumentTextBoundary(text, point.offset)
  })
}

/** Strict previous/next distance, no wrapping; a cross-kind note reuses that kind's last location. */
export function adjacentDocumentNote(model: DocumentModel, kind: DocumentNoteKind, direction: 'previous' | 'next',
  position: DocumentNoteNavigationPosition, memory: DocumentNoteNavigationMemory): string | undefined {
  if (!documentSupportsNotes(model) || !position.host && position.selection.tableSelection || position.host && position.host.kind !== 'note') return undefined
  const references = documentNoteReferenceRecords(model).filter(reference => reference.kind === kind && !reference.host && reference.point)
  if (position.host?.kind === 'note') {
    const { noteId, noteKind } = position.host
    const notes = noteKind === 'footnote' ? model.footnotes : model.endnotes
    if (notes?.[noteId]?.id !== noteId) return undefined
  }
  const remembered = memory.get(model)
  let selection = position.selection
  let noteId = position.host?.kind === 'note' ? position.host.noteId : undefined
  if (position.host?.kind === 'note' && position.host.noteKind !== kind) {
    const last = remembered[kind]
    noteId = last && references.some(reference => reference.note.id === last) ? last : undefined
    const first = textTargets(model)[0]
    if (!first) return undefined
    selection = remembered.body && bodySelectionExists(model, remembered.body) ? remembered.body : collapsedSelection({ ...first, offset: 0 })
  }
  if (!noteId && !bodySelectionExists(model, selection)) return undefined
  const active = noteId ? references.find(reference => reference.note.id === noteId) : undefined
  const origin = noteId ? active?.point
    : direction === 'next' ? orderedSelection(model, selection).end : orderedSelection(model, selection).start
  if (!origin) return undefined
  const order = new Map(textTargets(model).map((target, index) => [targetKey(target), index]))
  const start = order.get(targetKey(origin))
  if (start === undefined) return undefined
  const sign = direction === 'next' ? 1 : -1
  let best: typeof active
  let bestIndex = 0
  for (const reference of references) {
    const point = reference.point!, index = order.get(targetKey(point))
    if (index === undefined) continue
    // Native references can occupy distinct stream positions at a single UTF-16
    // boundary. Only an active note identifies a particular run at that offset.
    const delta = index - start || point.offset - origin.offset || (active ? reference.runIndex - active.runIndex : 0)
    if (sign * delta <= 0) continue
    if (!best || sign * (index - bestIndex || point.offset - best.point!.offset || reference.runIndex - best.runIndex) < 0) {
      best = reference
      bestIndex = index
    }
  }
  return best?.note.id
}

/** The upstream navigate operation defaults to the note body when an ID is supplied. */
export function documentNoteNavigationPosition(model: DocumentModel, kind: DocumentNoteKind, noteId: string,
  toReference = false): DocumentNoteNavigationPosition | undefined {
  if (!documentSupportsNotes(model)) return undefined
  if (toReference) {
    const location = documentNoteReferenceLocation(model, kind, noteId)
    return location ? { selection: collapsedSelection(location.point), ...(location.host ? { host: location.host } : {}) } : undefined
  }
  const note = (kind === 'footnote' ? model.footnotes : model.endnotes)?.[noteId]
  if (!note) return undefined
  const host: DocumentAuxiliaryBlockHost = { kind: 'note', noteKind: kind, noteId }
  const target = textTargets(documentModelForBlockHost(model, host))[0]
  return target ? { host, selection: collapsedSelection({ ...target, offset: 0 }) } : undefined
}
