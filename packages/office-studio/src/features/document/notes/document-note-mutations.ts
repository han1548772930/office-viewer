import { isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { collapsedSelection, orderedSelection, runText, runsForTarget, type DocumentSelection } from '../model/document-model'
import { documentModelForBlockHost } from '../services/document-block-host'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentNoteMutationPermissionTargets, documentNotePermissionTargets, documentNoteDeletionPermissionTargets, documentNoteMovementPermissionTargets } from '../permissions/document-note-permissions'
import { assertDocumentNoteSerializable } from './document-note-content'
import { deleteDocumentNote, insertDocumentNote, patchDocumentNote } from './document-note-editing'
import { documentNoteReferenceRecords } from './document-note-references'
import { renumberDocumentNotes } from './document-note-reference-sync'
import { setDocumentNoteSettings } from './document-note-settings'
import { editDocumentNoteBodyMarker } from './document-note-body-marker-mutation'
import { relocateDocumentNoteReference } from './document-note-move'
import { stageDocumentNoteMovement } from '../model/document-note-movements'
import { sealDocumentNoteInsertionCancellation, sealDocumentNoteReviewProof } from '../model/document-note-review-proof'
import { assertNativeDocumentProtectionAllows, DOCUMENT_REVIEW_ONLY_ERROR, isDocumentReviewOnly, nativeDocumentReviewProtection, setNativeDocumentReviewProtection } from '../model/document-review-protection'
import { documentRevisionState } from '../model/document-revisions'
import { documentNoteInsertionMovementDependencies, resolveDocumentNoteInsertions } from '../services/document-review-note-insertions'
import type { DocumentNoteMutationRequest } from './document-note-types'

export type { DocumentNoteMutationRequest, DocumentNoteInsertOptions, DocumentNoteKind, DocumentNotePatch, DocumentNoteDecorationControls } from './document-note-types'

export interface DocumentNoteMutationPlan {
  model: DocumentModel
  changed: boolean
  selection?: DocumentSelection
  host?: DocumentAuxiliaryBlockHost
  noteId?: string
}

/** UI, Facade and command entry points prepare one detached, fully checked candidate. */
export function prepareDocumentNoteMutation(before: DocumentModel, request: DocumentNoteMutationRequest,
  permission?: DocumentPermissionContext): DocumentNoteMutationPlan {
  assertDocumentNoteSerializable(request)
  if (!request || typeof request !== 'object' || Array.isArray(request) || !isDocumentNoteKind(request.kind)) throw new TypeError('注释命令参数无效。')
  if (!['insert', 'delete', 'move', 'edit-body-marker', 'update', 'update-text', 'settings'].includes(request.type)) throw new TypeError('未知的注释命令。')
  if (permission) {
    assertDocumentPermission(before.permissionRules ?? [], permission, 'edit', request.type === 'insert'
      ? permissionTargetsForSelection(before, collapsedSelection(orderedSelection(before, request.selection).end)) : request.type === 'move'
        ? [...documentNotePermissionTargets(before, request.kind, request.noteId), ...permissionTargetsForBlock(before, request.destination.blockId)]
        : request.type === 'edit-body-marker' ? [...documentNotePermissionTargets(before, request.kind, request.noteId),
          ...(request.destination ? permissionTargetsForBlock(before, request.destination.blockId) : [])]
        : request.type === 'delete' || request.type === 'update' ? documentNotePermissionTargets(before, request.kind, request.noteId) : [])
  }
  const candidate = cloneModel(before), plan: DocumentNoteMutationPlan = { model: candidate, changed: false }
  if (request.type === 'insert') {
    const result = insertDocumentNote(candidate, request.selection, request.kind, request.options)
    Object.assign(plan, { selection: result.selection, host: result.host, noteId: result.note.id })
  } else if (request.type === 'delete') {
    const reference = documentNoteReferenceRecords(before).find(reference => reference.kind === request.kind && reference.note.id === request.noteId)
    const nextRunId = reference?.block.runs[reference.runIndex + 1]?.id
    const insertion = documentRevisionState(before).notes?.find(change => change.noteKind === request.kind && change.noteId === request.noteId)
    const dependencies = insertion ? documentNoteInsertionMovementDependencies(before, insertion) : []
    if (insertion && dependencies.length) {
      assertNativeDocumentProtectionAllows(before, 'edit')
      const authors = [insertion.authorId ?? insertion.author, ...dependencies.map(entry => entry.move.authorId ?? entry.move.author)]
      const userId = permission?.userId ?? (isDocumentReviewOnly(before) ? insertion.authorId ?? insertion.author : undefined)
      if (isDocumentReviewOnly(before) && authors.some(author => author !== userId)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
      if (permission) for (const dependency of dependencies) {
        const targets = documentNoteMovementPermissionTargets(before, dependency.move)
        assertDocumentPermission(before.permissionRules ?? [], permission, 'view', targets)
        assertDocumentPermission(before.permissionRules ?? [], permission, 'edit', targets)
        for (const owner of dependency.archived?.chain ?? []) {
          const archiveTargets = documentNoteDeletionPermissionTargets(before, owner)
          assertDocumentPermission(before.permissionRules ?? [], permission, 'view', archiveTargets)
          assertDocumentPermission(before.permissionRules ?? [], permission, 'edit', archiveTargets)
        }
      }
      const protection = nativeDocumentReviewProtection(candidate)
      if (isDocumentReviewOnly(before)) setNativeDocumentReviewProtection(candidate, undefined)
      resolveDocumentNoteInsertions(candidate, new Set([insertion.id]), 'reject')
      if (isDocumentReviewOnly(before)) setNativeDocumentReviewProtection(candidate, protection)
      sealDocumentNoteInsertionCancellation(before, candidate, userId, authors)
    } else deleteDocumentNote(candidate, request.kind, request.noteId)
    if (reference?.point && !reference.linked) {
      const scoped = reference.host ? documentModelForBlockHost(candidate, reference.host) : candidate
      const runs = runsForTarget(scoped, reference.point), index = nextRunId ? runs.findIndex(run => run.id === nextRunId) : -1
      const offset = index >= 0 ? runText(runs.slice(0, index)).length : runText(runs).length
      plan.selection = collapsedSelection({ ...reference.point, offset })
      if (reference.host) plan.host = { ...reference.host }
    }
    plan.noteId = request.noteId
  } else if (request.type === 'move') {
    const move = relocateDocumentNoteReference(candidate, request.kind, request.noteId, request.destination)
    if (move) {
      stageDocumentNoteMovement(candidate, move)
      if (isDocumentReviewOnly(before)) sealDocumentNoteReviewProof(before, candidate, 'move')
      const reference = documentNoteReferenceRecords(candidate).find(entry => entry.kind === request.kind && entry.note.id === request.noteId)
      if (reference?.point) {
        plan.selection = collapsedSelection({ ...reference.point, offset: reference.offset + reference.run.text.length })
        if (reference.host) plan.host = { ...reference.host }
      }
    }
    plan.noteId = request.noteId
  } else if (request.type === 'edit-body-marker') {
    editDocumentNoteBodyMarker(candidate, request)
    plan.noteId = request.noteId
  } else if (request.type === 'update') {
    patchDocumentNote(candidate, request.kind, request.noteId, request.patch)
    plan.noteId = request.noteId
  } else if (request.type === 'update-text') {
    if (!request.values || typeof request.values !== 'object' || Array.isArray(request.values)) throw new TypeError('注释文字修改需要按标识提供。')
    for (const [id, text] of Object.entries(request.values)) {
      if (permission) assertDocumentPermission(before.permissionRules ?? [], permission, 'edit', documentNotePermissionTargets(before, request.kind, id))
      patchDocumentNote(candidate, request.kind, id, { text })
    }
  } else if (setDocumentNoteSettings(candidate, request.kind, request.settings, request.sectionId, request.suppressEndnotes, request.decorationContentControls)) {
    renumberDocumentNotes(candidate)
  }
  plan.changed = JSON.stringify(before) !== JSON.stringify(candidate)
  if (permission && plan.changed) assertDocumentPermission(before.permissionRules ?? [], permission, 'edit', documentNoteMutationPermissionTargets(before, candidate))
  return plan
}
