import type { DocumentModel } from '../../../domain/model'
import { assertNativeDocumentProtectionAllows, noteRestrictedDocumentMutation } from '../model/document-review-protection'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import type { DocumentSelection } from '../model/document-model'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection } from '../permissions/document-permissions'
import { documentModelForBlockHost } from '../services/document-block-host'
import { createDocumentThreadComment, deleteDocumentCommentMessage, deleteDocumentThreadComment, editDocumentCommentMessage,
  replyToDocumentThreadComment, setDocumentThreadCommentResolved, type DocumentCommentActor } from './thread-comments'
import { cloneModel } from '../../../domain/serialization'

export type DocumentCommentEdit =
  | { kind: 'create'; selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost; text: string }
  | { kind: 'reply'; commentId: string; text: string; mentions?: readonly { userId: string; label: string }[] }
  | { kind: 'edit'; commentId: string; messageId: string; text: string }
  | { kind: 'delete'; commentId: string }
  | { kind: 'deleteMessage'; commentId: string; messageId: string }
  | { kind: 'resolve'; commentId: string; resolved: boolean }

/** Read the selection in its own story, but publish only the resulting thread.
 * In particular, creating a header comment must not republish the header. */
export function applyDocumentCommentEdit(candidate: DocumentModel, edit: DocumentCommentEdit, actor: DocumentCommentActor): string | undefined {
  assertNativeDocumentProtectionAllows(candidate, 'comment')
  if (actor.readOnly) throw new Error('当前工作台只读，不能更改评论。')
  const rules = candidate.permissionRules ?? []
  assertDocumentPermission(rules, actor, 'view')
  assertDocumentPermission(rules, actor, 'comment')
  const before = cloneModel(candidate)
  let id: string | undefined
  if (edit.kind === 'create') {
    if (typeof edit.text !== 'string') throw new TypeError('评论内容必须为文本。')
    const story = edit.host ? documentModelForBlockHost(candidate, edit.host) : candidate
    assertDocumentPermission(rules, actor, 'view', permissionTargetsForSelection(story, edit.selection))
    const thread = createDocumentThreadComment(story, edit.selection, edit.text, actor)
    id = thread.id
    if (story !== candidate) {
      assertDocumentPermission(rules, actor, 'view', thread.anchor.flatMap(anchor => permissionTargetsForBlock(candidate, anchor.blockId)))
      const threads = candidate.comments ??= {}
      threads[id] = thread
    }
  } else {
    const thread = candidate.comments && Object.hasOwn(candidate.comments, edit.commentId) ? candidate.comments[edit.commentId] : undefined
    if (!thread) throw new RangeError('评论已删除。')
    assertDocumentPermission(rules, actor, 'view', thread.anchor.flatMap(anchor => permissionTargetsForBlock(candidate, anchor.blockId)))
    id = thread.id
    switch (edit.kind) {
      case 'reply': {
        if (edit.mentions !== undefined && (!Array.isArray(edit.mentions) || edit.mentions.some(mention =>
          !mention || typeof mention.userId !== 'string' || typeof mention.label !== 'string'))) throw new TypeError('评论提及对象无效。')
        const mentions = edit.mentions?.map(({ userId, label }) => ({ userId, label }))
        replyToDocumentThreadComment(candidate, id, edit.text, actor, undefined, mentions)
        break
      }
      case 'edit': editDocumentCommentMessage(candidate, id, edit.messageId, edit.text, actor); break
      case 'delete': deleteDocumentThreadComment(candidate, id, actor); break
      case 'deleteMessage': deleteDocumentCommentMessage(candidate, id, edit.messageId, actor); break
      case 'resolve':
        if (typeof edit.resolved !== 'boolean') throw new TypeError('评论处理状态必须为布尔值。')
        setDocumentThreadCommentResolved(candidate, id, edit.resolved, actor); break
      default: throw new TypeError('未知的评论操作。')
    }
  }
  noteRestrictedDocumentMutation(before, candidate, 'comment', actor)
  return id
}
