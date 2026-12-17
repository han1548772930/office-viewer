import { DocBlockType, DocInputKind, documentNotesByKind, isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { sameDocumentNoteTableFocus, sameDocumentNoteObjectFocus, sameDocumentInputLocation, type DocumentNoteTableFocus, type DocumentInputSession } from '../model/document-input-session'
import { collapsedSelection, runText, runsForTarget, sameTarget, tableForBlock, textTargets, type DocumentTableViewSelection, type DocumentPoint } from '../model/document-model'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentStructuredChildContainers, isDocumentStructuredBlock } from '../model/document-structural-blocks'
import { documentTableCellContentContainers } from '../model/document-table-continuations'
import { documentNoteImageTarget } from '../services/document-note-image-target'
import { documentNoteTablePosition } from './document-note-navigation'
import { documentModelForBlockHost } from '../services/document-block-host'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import type { DocumentNoteKind } from '../notes/document-note-types'
import { documentNoteReferenceLocation } from '../notes/document-note-references'
import { documentNotePermissionTargets } from '../permissions/document-note-permissions'
import { permissionTargetsForSelection, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'

export type DocumentNoteCanvasNavigationRequest = {
  source: DocumentModel; originHost?: DocumentAuxiliaryBlockHost; inputSession?: DocumentInputSession
} & ({ type: 'note'; kind: DocumentNoteKind; noteId: string; toReference: boolean; point?: DocumentPoint; imageId?: string; tableSelection?: DocumentTableViewSelection }
  | { type: 'body'; point: DocumentPoint })

export interface DocumentNoteCanvasContext {
  source: DocumentModel; host?: DocumentAuxiliaryBlockHost; session?: DocumentInputSession; requireSession?: boolean; disabled?: boolean;
  permission?: DocumentPermissionContext
}

/** The properties dialog observes an existing structural selection. Neither
 * expanding a merged axis nor inventing a text target is valid here. */
export function documentNoteTablePropertiesMatch(view: DocumentTableViewSelection, input: {
  tableId?: string; range?: DocumentTableViewSelection['range']; kind?: string
}): boolean {
  if (input.kind === 'move' || input.tableId !== undefined && input.tableId !== view.tableId) return false
  const range = input.range
  return range === undefined || range.startRow === view.range.startRow && range.endRow === view.range.endRow
    && range.startColumn === view.range.startColumn && range.endColumn === view.range.endColumn
}

/** Only acknowledge the synchronous clear of this exact input session. */
export function documentNoteClearCurrent(before: DocumentInputSession, current: DocumentInputSession | undefined): boolean {
  return !before.valid && !!(before.noteTable || before.noteObject) && !!current?.noteFocusCleared
    && current.generation === before.generation + 1 && current.modelRevision === before.modelRevision
    && !current.valid && !current.noteObject && !current.noteTable && sameDocumentInputLocation(before.location, current.location)
}

/** The navigation itself changes the input generation. Only a live session in
 * the intended note at the same document revision can accept its next action. */
export function documentNoteArrivalCurrent(host: Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>,
  before: DocumentInputSession | undefined, current: DocumentInputSession | undefined, imageId?: string): boolean {
  if (!before) return !current
  if (!current || before.modelRevision !== current.modelRevision || !before.valid && !before.noteObject && !before.noteTable && !before.noteFocusCleared) return false
  if (current.noteTable || current.noteFocusCleared) return false
  if (current.noteObject) return !current.valid && !!imageId && current.generation === before.generation + 1
    && sameDocumentInputLocation(before.location, current.location)
    && sameDocumentNoteObjectFocus(current.noteObject, { host, imageId })
  return current.valid && current.generation === before.generation + 1
    && current.location.kind === DocInputKind.Body && !current.location.stored && sameDocumentBlockHost(host, current.location.host)
}

/** Reusing a selected header or cell does not issue a second focus operation. */
export function documentNoteTableContextCurrent(focus: DocumentNoteTableFocus, before: DocumentInputSession | undefined,
  current: DocumentInputSession | undefined): boolean {
  if (!before) return !current
  if (!current || current.valid || current.noteObject || current.noteFocusCleared || !sameDocumentNoteTableFocus(focus, current.noteTable)
    || !before.valid && !before.noteObject && !before.noteTable && !before.noteFocusCleared
    || before.modelRevision !== current.modelRevision || !sameDocumentInputLocation(before.location, current.location)) return false
  return current.generation === before.generation + (sameDocumentNoteTableFocus(before.noteTable, focus) ? 0 : 1)
}

function validPoint(model: DocumentModel, point: DocumentPoint): boolean {
  return textTargets(model).some(target => sameTarget(target, point)) && Number.isSafeInteger(point.offset)
    && point.offset >= 0 && point.offset <= runText(runsForTarget(model, point)).length
    && isDocumentTextBoundary(runText(runsForTarget(model, point)), point.offset)
}

/** Source, input revision and generation guard both glyph and preview actions. */
export function documentNoteCanvasRequestCurrent(request: DocumentNoteCanvasNavigationRequest, context: DocumentNoteCanvasContext): boolean {
  if (context.disabled || request.source !== context.source || !sameDocumentBlockHost(request.originHost, context.host)) return false
  const captured = request.inputSession, current = context.session
  if (context.requireSession && (!captured || !current)) return false
  if (captured) {
    if (!current || captured.generation !== current.generation || captured.modelRevision !== current.modelRevision
      || !sameDocumentInputLocation(captured.location, current.location)) return false
    if (captured.noteTable || current.noteTable) {
      if (captured.valid || current.valid || captured.noteObject || current.noteObject || !sameDocumentNoteTableFocus(captured.noteTable, current.noteTable)
        || !sameDocumentBlockHost(context.host, current.noteTable?.host)) return false
    } else if (captured.noteObject || current.noteObject) {
      if (captured.valid || current.valid || !sameDocumentNoteObjectFocus(captured.noteObject, current.noteObject)
        || !sameDocumentBlockHost(context.host, current.noteObject?.host)) return false
    } else if (captured.noteFocusCleared || current.noteFocusCleared) {
      if (!captured.noteFocusCleared || !current.noteFocusCleared || captured.valid || current.valid || context.host || request.type !== 'note') return false
    } else if (!captured.valid || !current.valid) return false
  }
  const permission = context.permission ?? { documentId: context.source.id ?? '', userId: 'local-user' }
  if (request.type === 'body') return validPoint(context.source, request.point)
    && resolveDocumentPermission(context.source.permissionRules ?? [], permission, 'view',
      permissionTargetsForSelection(context.source, collapsedSelection(request.point))).allowed
  if (!isDocumentNoteKind(request.kind) || typeof request.noteId !== 'string' || !request.noteId.trim()) return false
  const note = documentNotesByKind(context.source, request.kind)?.[request.noteId]
  if (!note || note.id !== request.noteId) return false
  if (request.tableSelection !== undefined) return !!request.tableSelection && !request.toReference && !request.point && request.imageId === undefined
    && !!documentNoteTablePosition(context.source, { kind: 'note', noteKind: request.kind, noteId: request.noteId }, permission, request.tableSelection)
  if (request.toReference) {
    if (request.imageId !== undefined || request.point !== undefined) return false
    const location = documentNoteReferenceLocation(context.source, request.kind, request.noteId)
    if (!location) return false
    const scoped = location.host ? documentModelForBlockHost(context.source, location.host) : context.source
    return resolveDocumentPermission(context.source.permissionRules ?? [], permission, 'view',
      permissionTargetsForSelection(scoped, collapsedSelection(location.point))).allowed
  }
  if (!resolveDocumentPermission(context.source.permissionRules ?? [], permission, 'view', documentNotePermissionTargets(context.source, request.kind, request.noteId)).allowed) return false
  if (request.imageId === undefined && !request.point) return true
  const scoped = documentModelForBlockHost(context.source, { kind: 'note', noteKind: request.kind, noteId: request.noteId })
  if (request.imageId !== undefined && (typeof request.imageId !== 'string' || !request.imageId.trim()
    || documentNoteImageTarget(scoped, permission, request.imageId, textTargets(scoped).length > 0) !== request.imageId)) return false
  return !request.point || validPoint(scoped, request.point)
}

export interface DocumentNotePreview { kind: DocumentNoteKind; noteId: string; label: string; text: string; truncated: boolean }

/** Collect at most 500 source characters and six lines without flattening a large note tree. */
export function documentNotePreview(model: DocumentModel, kind: DocumentNoteKind, noteId: string,
  labels?: ReadonlyMap<string, DocumentNoteLabel>, permission?: DocumentPermissionContext): DocumentNotePreview | undefined {
  const note = documentNotesByKind(model, kind)?.[noteId]
  if (!note) return undefined
  if (!resolveDocumentPermission(model.permissionRules ?? [], permission ?? { documentId: model.id ?? '', userId: 'local-user' }, 'view',
    documentNotePermissionTargets(model, kind, noteId)).allowed) return undefined
  let text = '', lines = 1, truncated = false, stopped = false
  const append = (value: string) => {
    if (stopped) { if (value) truncated = true; return }
    for (const character of value) {
      const normalized = character === '\r' ? '' : character
      if (!normalized) continue
      if (text.length + normalized.length > 500 || normalized === '\n' && lines >= 6) { truncated = true; stopped = true; return }
      text += normalized
      if (normalized === '\n') lines++
    }
  }
  let paragraphs = 0
  const visit = (blocks: DocumentModel['blocks'], depth: number) => {
    if (depth > 64) { truncated = true; stopped = true; return }
    for (const block of blocks) {
      if (stopped) { truncated = true; return }
      const table = tableForBlock(block)
      if (table) {
        for (const row of table.rows) for (const cell of row.cells) for (const content of documentTableCellContentContainers(cell)) {
          visit(content, depth + 1)
          if (stopped) return
        }
      } else if (isDocumentStructuredBlock(block)) {
        for (const content of documentStructuredChildContainers(block)) {
          visit(content, depth + 1)
          if (stopped) return
        }
      } else {
        if (paragraphs++) append('\n')
        if (block.type === DocBlockType.Image) append('[图片]')
        else if (block.type === DocBlockType.Divider) append('—')
        else for (const run of block.runs) { append(run.text); if (stopped) break }
      }
    }
  }
  if (note.content?.blocks) visit(note.content.blocks, 0)
  else if (note.content) for (const run of note.content.runs) { append(run.text); if (stopped) break }
  else append(note.text)
  return { kind, noteId, label: labels?.get(`${kind}:${noteId}`)?.label ?? note.customMark ?? '', text, truncated }
}
