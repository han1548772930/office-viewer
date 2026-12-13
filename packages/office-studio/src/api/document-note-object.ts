import type { OfficeStudio } from './office-studio.ts'
import { assertDocumentBodySerializable } from './document-body-codec.ts'
import { workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { sameDocumentNoteTableFocus, sameDocumentNoteObjectFocus, SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION, SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION, type DocumentNoteObjectFocus, type DocumentNoteTableFocus } from '../features/document/model/document-input-session.ts'
import { resolveDocumentEditorSelection } from './document-editor-commands.ts'
import { applyDocumentNoteTableEdit, type DocumentNoteTableEditResult } from '../features/document/commands/table-commands.ts'
import { isDocumentNoteTableCommand, type DocumentNoteTableCommand } from '../features/document/commands/table-command-types.ts'
import { resolveDocumentNoteTableFocus, resolveDocumentNoteObjectFocus } from '../features/document/controllers/document-note-navigation.ts'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../features/document/services/document-block-host.ts'
import { applyDocumentNoteImageCommand, type DocumentImageObjectCommand } from '../features/document/commands/document-image-commands.ts'
import { assertDocumentPermission, permissionTargetsForSelection, resolveDocumentPermission } from '../features/document/permissions/document-permissions.ts'
import { documentNotePermissionTargets } from '../features/document/permissions/document-note-permissions.ts'

export const CLEAR_DOCUMENT_NOTE_FOCUS_OPERATION = 'doc.operation.clear-note-focus'
export const EDIT_DOCUMENT_NOTE_IMAGE_COMMAND = 'doc.command.edit-note-image'
export interface DocumentNoteTableRequest { unitId: string; focus: DocumentNoteTableFocus }
export interface DocumentNoteObjectRequest { unitId: string; focus: DocumentNoteObjectFocus }
export interface DocumentNoteImageRequest extends DocumentNoteObjectRequest {
  command: DocumentImageObjectCommand
  revision: number
  generation: number
}

export function captureNoteObjectRequest(api: OfficeStudio, id: string, input: unknown) {
  if (id !== CLEAR_DOCUMENT_NOTE_FOCUS_OPERATION && id !== SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION && id !== SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION && id !== EDIT_DOCUMENT_NOTE_IMAGE_COMMAND) return
  assertDocumentBodySerializable(input)
  const unitId = (input as DocumentNoteObjectRequest)?.unitId
  if (typeof unitId !== 'string' || !unitId.trim()) throw new TypeError('无效的注释文档。')
  const source = api.getDocumentModel(unitId), user = api.currentUserId, revision = api.getDocumentRevision(unitId)
  const generation = api.getDocumentInputState(unitId)?.generation, signature = workbookCommandParamsSignature(input)
  const history = api.editor.history.captureSavepoint(unitId).generation
  return { unitId, assertCurrent() {
    assertDocumentBodySerializable(input)
    if (!source || api.getDocumentModel(unitId) !== source || user !== api.currentUserId || revision !== api.getDocumentRevision(unitId)
      || history !== api.editor.history.captureSavepoint(unitId).generation || generation !== api.getDocumentInputState(unitId)?.generation
      || signature !== workbookCommandParamsSignature(input)) throw new RangeError('注释对象、用户或文档已经变化。')
  } }
}

export interface DocumentNoteTableCommandRequest {
  unitId: string
  noteTable: DocumentNoteTableFocus
  command: DocumentNoteTableCommand
  revision: number
  generation: number
}

export function editNoteTable(api: OfficeStudio, request: DocumentNoteTableCommandRequest, label: string, publish: () => void): boolean {
  const { unitId, noteTable, command, generation, revision } = request
  if (!command || !isDocumentNoteTableCommand(command) || 'host' in command || 'segmentId' in command
    || Object.keys(request).some(key => !['unitId', 'noteTable', 'command', 'generation', 'revision'].includes(key))) return false
  const session = api.getDocumentInputState(unitId), model = api.getDocumentModel(unitId)
  if (!model || !session?.noteTable || session.modelRevision !== revision || session.generation !== generation
    || api.getDocumentRevision(unitId) !== revision || !sameDocumentNoteTableFocus(session.noteTable, noteTable)) return false
  const context = { documentId: unitId, userId: api.currentUserId, oformRoles: api.getDocumentFormRoles(unitId) }
  const target = resolveDocumentNoteTableFocus(model, session.noteTable, context)
  if (!target) return false
  const { host } = target
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', documentNotePermissionTargets(model, host.noteKind, host.noteId))
  let result: DocumentNoteTableEditResult | undefined
  const changed = api.commitDocument(unitId, label, draft => {
    const scoped = documentModelForBlockHost(draft, host, true), original = scoped.blocks
    result = applyDocumentNoteTableEdit(scoped, target.tableSelection, command, context)
    // The table planner only replaces the scoped model when the mutation changed it.
    if (scoped.blocks !== original) applyDocumentBlockHostModel(draft, host, scoped)
  })
  const latest = api.getDocumentModel(unitId)
  if (!changed || !result || !latest || api.activeDocumentId !== unitId || api.editor.state.activeKind !== 'document'
    || api.currentUserId !== context.userId || api.getDocumentRevision(unitId) !== revision + 1) return changed
  const current = { ...context, oformRoles: api.getDocumentFormRoles(unitId) }
  // Revalidate the destination after commit listeners have run. An unavailable
  // destination must not report a failed edit or revive the old selection.
  if (result.kind === 'table') {
    const focus = resolveDocumentNoteTableFocus(latest, { host, tableSelection: result.tableSelection }, current)
    if (!focus) return changed
    result = { kind: 'table', tableSelection: focus.tableSelection }
  } else if (result.kind === 'image') {
    if (!resolveDocumentNoteObjectFocus(latest, { host, imageId: result.imageId }, current)) return changed
  } else if (result.kind === 'text') {
    try {
      const selection = resolveDocumentEditorSelection(latest, result.selection, host)
      const targets = [...documentNotePermissionTargets(latest, host.noteKind, host.noteId),
        ...permissionTargetsForSelection(documentModelForBlockHost(latest, host), selection)]
      if (!resolveDocumentPermission(latest.permissionRules ?? [], current, 'view', targets).allowed) return changed
      result = { kind: 'text', selection }
    } catch (error) {
      if (error instanceof RangeError || error instanceof TypeError) return changed
      throw error
    }
  }
  if (api.documentInput.renewNoteTableEdit(unitId, target, result, revision + 1, generation)) publish()
  return changed
}

export function editNoteImage(api: OfficeStudio, request: DocumentNoteImageRequest, publish: () => void): boolean {
  const { unitId, focus, command, generation, revision } = request
  const session = api.getDocumentInputState(unitId), model = api.getDocumentModel(unitId)
  if (!model || !session?.noteObject || session.modelRevision !== revision || session.generation !== generation
    || api.getDocumentRevision(unitId) !== revision || !sameDocumentNoteObjectFocus(session.noteObject, focus)) return false
  const context = { documentId: unitId, userId: api.currentUserId, oformRoles: api.getDocumentFormRoles(unitId) }
  const target = resolveDocumentNoteObjectFocus(model, focus, context)
  if (!target || command?.imageId !== target.imageId || !['doc.command.update-image', 'doc.command.replace-image',
    'doc.command.remove-image', 'doc.command.reset-image-size', 'doc.command.arrange-image'].includes(command.id)) return false
  const { host } = target
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', documentNotePermissionTargets(model, host.noteKind, host.noteId))
  const changed = api.commitDocument(unitId, '编辑注释图片', draft => {
    const scoped = documentModelForBlockHost(draft, host, true)
    applyDocumentNoteImageCommand(scoped, command, context)
    applyDocumentBlockHostModel(draft, host, scoped)
  })
  const latest = api.getDocumentModel(unitId)
  if (changed && latest && api.currentUserId === context.userId && api.getDocumentRevision(unitId) === revision + 1
    && resolveDocumentNoteObjectFocus(latest, target, { ...context, oformRoles: api.getDocumentFormRoles(unitId) })
    && api.documentInput.renewNoteObject(unitId, target, revision + 1, generation)) publish()
  return changed
}
