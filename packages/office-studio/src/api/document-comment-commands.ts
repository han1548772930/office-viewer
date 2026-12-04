import type { OfficeStudio } from './office-studio'
import { applyDocumentCommentEdit, type DocumentCommentEdit } from '../features/document/comments/document-comment-edit'

export const DOCUMENT_COMMENT_COMMAND = 'doc.command.edit-thread-comment'
export interface DocumentCommentCommandInput {
  unitId: string
  expectedRevision?: number
  edit: DocumentCommentEdit
}
export interface DocumentCommentCommandResult { changed: boolean; commentId?: string }

export function registerDocumentCommentCommands(api: OfficeStudio): void {
  api.registerCommand<DocumentCommentCommandInput, DocumentCommentCommandResult>(DOCUMENT_COMMENT_COMMAND, input => {
    const { unitId, expectedRevision } = input
    if (!api.getDocumentModel(unitId) || expectedRevision !== undefined && api.getDocumentRevision(unitId) !== expectedRevision) {
      throw new Error('评论所在文档已改变，请重新选择。')
    }
    api.assertContentReadAllowed(unitId)
    const userId = api.currentUserId
    let commentId: string | undefined
    const changed = api.commitDocument(unitId, 'Edit document comment', candidate => {
      commentId = applyDocumentCommentEdit(candidate, input.edit, { documentId: unitId, userId, displayName: userId, readOnly: api.isReadOnly })
    })
    return { changed, ...(changed && commentId ? { commentId } : {}) }
  })
}
