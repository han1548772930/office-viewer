import type { DocumentModel } from '../domain/model'
import type { OfficeStudio } from './office-studio'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { createDocumentRevisionPreview, readDocumentReview, resolveDocumentRevisions, setDocumentRevisionTracking,
  type DocumentReviewState, type DocumentRevisionDecision, type DocumentRevisionDecisionResult, type DocumentRevisionPreviewMode,
  type DocumentRevisionScope } from '../features/document/services/document-review'

export const DOCUMENT_REVIEW_COMMANDS = {
  open: 'doc.operation.open-review', state: 'doc.operation.review-state', preview: 'doc.operation.preview-revisions',
  tracking: 'doc.command.set-revision-tracking', resolve: 'doc.command.resolve-revisions',
} as const
export const DOCUMENT_REVIEW_PANEL_ACTIONS = [
  'open', 'toggle', 'previous', 'next', 'accept', 'reject', 'accept-and-next', 'reject-and-next',
  'accept-all', 'reject-all', 'accept-selection', 'reject-selection', 'original', 'final',
] as const
export type DocumentReviewPanelAction = typeof DOCUMENT_REVIEW_PANEL_ACTIONS[number]
export function isDocumentReviewPanelAction(value: unknown): value is DocumentReviewPanelAction {
  return DOCUMENT_REVIEW_PANEL_ACTIONS.some(action => action === value)
}
export interface DocumentReviewExecutionContext { unitId: string; expectedRevision?: number; expectedHistoryGeneration?: number }

export function registerDocumentRevisionCommands(api: OfficeStudio): void {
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
    return readDocumentReview(model, permission(input.unitId), showUnresolved)
  })
  api.registerCommand<DocumentReviewExecutionContext & { enabled: boolean }, boolean>(DOCUMENT_REVIEW_COMMANDS.tracking, input => {
    current(input)
    return api.commitDocument(input.unitId, 'Track changes', draft => setDocumentRevisionTracking(draft, input.enabled, permission(input.unitId)))
  })
  api.registerCommand<DocumentReviewExecutionContext & { decision: DocumentRevisionDecision; scope: DocumentRevisionScope }, DocumentRevisionDecisionResult>(DOCUMENT_REVIEW_COMMANDS.resolve, input => {
    current(input)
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
