import type { OfficeStudio } from './office-studio.ts'
import { assertDocumentBodySerializable } from './document-body-codec.ts'
import { workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { sameDocumentNoteObjectFocus, SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION, type DocumentNoteObjectFocus } from '../features/document/model/document-input-session.ts'
import { resolveDocumentNoteObjectFocus } from '../features/document/controllers/document-note-navigation.ts'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../features/document/services/document-block-host.ts'
import { applyDocumentNoteImageCommand, type DocumentImageObjectCommand } from '../features/document/commands/document-image-commands.ts'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions.ts'
import { documentNotePermissionTargets } from '../features/document/permissions/document-note-permissions.ts'

export const EDIT_DOCUMENT_NOTE_IMAGE_COMMAND = 'doc.command.edit-note-image'
export interface DocumentNoteObjectRequest { unitId: string; focus: DocumentNoteObjectFocus }
export interface DocumentNoteImageRequest extends DocumentNoteObjectRequest {
  command: DocumentImageObjectCommand
  revision: number
  generation: number
}

export function captureNoteObjectRequest(api: OfficeStudio, id: string, input: unknown) {
  if (id !== SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION && id !== EDIT_DOCUMENT_NOTE_IMAGE_COMMAND) return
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
