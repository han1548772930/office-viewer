import { shallowReactive } from 'vue'
import type { OfficeComputeClient } from '../compute/client'
import type { DocumentModel } from '../domain/model'
import type { OfficeStudio } from './office-studio'
import { registerDocumentReviewProtectionCommands } from './document-review-protection-commands'
import { assertDocumentReviewUnlocked } from '../features/document/model/document-review-protection'
import { registerDocumentCommentCommands } from './document-comment-commands'
import { registerDocumentComparisonCommands } from './document-comparison-commands'
import { registerDocumentAutoCorrectCommands } from './document-auto-correct-commands'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { prepareDocumentRevisionCandidate, type DocumentRevisionActor } from '../features/document/model/document-revisions'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions, setDocumentRevisionTracking,
  type DocumentReviewState, type DocumentRevisionDecision, type DocumentRevisionDecisionResult, type DocumentRevisionPreviewMode,
  type DocumentRevisionScope } from '../features/document/services/document-review'

export const DOCUMENT_REVIEW_COMMANDS = {
  open: 'doc.operation.open-review', state: 'doc.operation.review-state', preview: 'doc.operation.preview-revisions',
  tracking: 'doc.command.set-revision-tracking', localTracking: 'doc.operation.set-local-revision-tracking', resolve: 'doc.command.resolve-revisions',
} as const
export const DOCUMENT_REVIEW_PANEL_ACTIONS = [
  'open', 'toggle', 'previous', 'next', 'accept', 'reject', 'accept-and-next', 'reject-and-next',
  'accept-all', 'reject-all', 'accept-selection', 'reject-selection', 'original', 'final', 'markup', 'autocorrect',
  'local-on', 'local-off', 'global-on', 'global-off', 'compare', 'combine',
] as const
export type DocumentReviewPanelAction = typeof DOCUMENT_REVIEW_PANEL_ACTIONS[number]
export function isDocumentReviewPanelAction(value: unknown): value is DocumentReviewPanelAction {
  return DOCUMENT_REVIEW_PANEL_ACTIONS.some(action => action === value)
}
/** Reading, locating and previewing revisions remain available in a readonly document. */
export function documentReviewActionRequiresWrite(action: DocumentReviewPanelAction): boolean {
  return !['open', 'previous', 'next', 'original', 'final', 'markup', 'autocorrect'].includes(action)
}
export interface DocumentReviewExecutionContext { unitId: string; expectedRevision?: number; expectedHistoryGeneration?: number }

// Accepted project extension: a user's session preference is separate from the
// document's persistent flag. A reopened history owner cannot inherit it.
const localRevisionTracking = new WeakMap<object, Map<string, boolean>>()
function trackingPreferences(api: OfficeStudio, unitId: string): Map<string, boolean> | undefined {
  const owner = api.editor.history.units[unitId]
  if (!owner) return
  let preferences = localRevisionTracking.get(owner)
  if (!preferences) {
    preferences = shallowReactive(new Map<string, boolean>())
    localRevisionTracking.set(owner, preferences)
  }
  return preferences
}

export function documentRevisionTrackingOverride(api: OfficeStudio, unitId: string, userId = api.currentUserId): boolean | undefined {
  return trackingPreferences(api, unitId)?.get(userId)
}

export function prepareDocumentRevisionActor(api: OfficeStudio, unitId: string, userId: string, candidate: DocumentModel): DocumentRevisionActor {
  return prepareDocumentRevisionCandidate(candidate, { userId, trackingOverride: documentRevisionTrackingOverride(api, unitId, userId) })
}

export function registerDocumentRevisionCommands(api: OfficeStudio, client: OfficeComputeClient): void {
  registerDocumentReviewProtectionCommands(api, client)
  registerDocumentCommentCommands(api)
  registerDocumentComparisonCommands(api)
  registerDocumentAutoCorrectCommands(api)
  const current = (input: DocumentReviewExecutionContext) => {
    const model = api.getDocumentModel(input.unitId)
    if (api.isDisposed || !model || input.expectedRevision !== undefined && input.expectedRevision !== api.getDocumentRevision(input.unitId)
      || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== api.editor.history.captureSavepoint(input.unitId).generation) {
      throw new Error('文档修订状态已改变。请重新选择。')
    }
    api.assertContentReadAllowed(input.unitId)
    return model
  }
  const permission = (unitId: string) => ({ documentId: unitId, userId: api.currentUserId })
  api.registerCommand<DocumentReviewExecutionContext, DocumentReviewState>(DOCUMENT_REVIEW_COMMANDS.state, input => {
    const model = current(input)
    let showUnresolved = false
    try { assertDocumentSnapshotViewPermission(model, api.currentUserId); showUnresolved = true } catch { /* Restricted view. */ }
    return readDocumentReview(model, permission(input.unitId), showUnresolved, documentRevisionTrackingOverride(api, input.unitId))
  })
  api.registerCommand<DocumentReviewExecutionContext & { enabled: boolean }, boolean>(DOCUMENT_REVIEW_COMMANDS.tracking, input => {
    current(input)
    const preferences = trackingPreferences(api, input.unitId), userId = api.currentUserId
    const changed = api.commitDocument(input.unitId, 'Track changes', draft => setDocumentRevisionTracking(draft, input.enabled, permission(input.unitId)))
    return (preferences?.delete(userId) ?? false) || changed
  })
  api.registerCommand<DocumentReviewExecutionContext & { enabled: boolean | null }, boolean>(DOCUMENT_REVIEW_COMMANDS.localTracking, input => {
    const model = current(input), context = permission(input.unitId)
    if (api.isReadOnly) throw new Error('当前工作台只读，不能更改修订跟踪。')
    assertDocumentPermission(model.permissionRules ?? [], context, 'view')
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit')
    assertDocumentReviewUnlocked(model)
    if (input.enabled !== null && typeof input.enabled !== 'boolean') throw new TypeError('本人的修订跟踪开关无效。')
    const preferences = trackingPreferences(api, input.unitId)
    if (!preferences) throw new Error('修订会话已关闭。')
    if (input.enabled === null) return preferences.delete(context.userId)
    if (preferences.get(context.userId) === input.enabled) return false
    preferences.set(context.userId, input.enabled)
    return true
  })
  api.registerCommand<DocumentReviewExecutionContext & { decision: DocumentRevisionDecision; scope: DocumentRevisionScope }, DocumentRevisionDecisionResult>(DOCUMENT_REVIEW_COMMANDS.resolve, input => {
    const model = current(input)
    if ('all' in input.scope) assertDocumentSnapshotViewPermission(model, api.currentUserId)
    let result: DocumentRevisionDecisionResult = { resolved: [] }
    api.commitDocument(input.unitId, input.decision === 'accept' ? 'Accept tracked changes' : 'Reject tracked changes', draft => {
      result = resolveDocumentRevisions(draft, input.decision, input.scope, permission(input.unitId))
    })
    return result
  })
  api.registerCommand<DocumentReviewExecutionContext & { mode: DocumentRevisionPreviewMode }, DocumentModel>(DOCUMENT_REVIEW_COMMANDS.preview, input => {
    const model = current(input)
    assertDocumentSnapshotViewPermission(model, api.currentUserId)
    return createDocumentRevisionPreview(model, input.mode)
  })
}
