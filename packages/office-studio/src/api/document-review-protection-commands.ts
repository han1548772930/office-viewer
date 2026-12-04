import type { OfficeComputeClient } from '../compute/client'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { applyAuthorizedDocumentReviewProtection, hasEnforcedNativeDocumentProtection, isDocumentReviewOnly,
  nativeDocumentReviewProtection, type NativeDocumentReviewProtection } from '../features/document/model/document-review-protection'
import { prepareDocumentReviewProtectionPassword, validateDocumentReviewPassword, verifyDocumentReviewProtectionPassword,
  type DocumentReviewProtectionRuntime } from '../features/document/services/document-review-password'
import type { DocumentReviewExecutionContext } from './document-revision-commands'
import type { OfficeStudio } from './office-studio'

export const DOCUMENT_REVIEW_PROTECTION_COMMANDS = {
  protect: 'doc.command.protect-review-only', unprotect: 'doc.command.unprotect-review-only',
} as const
export interface DocumentReviewProtectionCommandContext extends DocumentReviewExecutionContext { expectedUserId?: string }
const secrets = new WeakMap<object, DocumentReviewProtectionRuntime & { password: string }>()

/** Do not put plaintext passwords in command parameters, events or history. */
export function withDocumentReviewPassword<T extends object>(input: T, password: string, runtime: DocumentReviewProtectionRuntime = {}): T {
  validateDocumentReviewPassword(password)
  secrets.set(input, { ...runtime, password })
  return input
}

/** ONLYOFFICE web-apps f79972a: DocProtection.onProtectDocClick, review-only.
 * Prepare an optional native password off the UI thread, then check the same
 * document, user and history again before committing Word settings. */
export function registerDocumentReviewProtectionCommands(api: OfficeStudio, client: OfficeComputeClient): void {
  for (const protect of [true, false]) api.registerCommand<DocumentReviewProtectionCommandContext, boolean>(
    protect ? DOCUMENT_REVIEW_PROTECTION_COMMANDS.protect : DOCUMENT_REVIEW_PROTECTION_COMMANDS.unprotect, async input => {
      const secret: DocumentReviewProtectionRuntime & { password: string } = secrets.get(input) ?? { password: '' }
      secrets.delete(input)
      const { unitId, expectedRevision, expectedHistoryGeneration, expectedUserId } = input
      const model = api.getDocumentModel(unitId), userId = api.currentUserId, revision = api.getDocumentRevision(unitId)
      if (!model || api.isDisposed) throw new Error('受保护的文档已关闭。')
      const historyUnit = api.editor.history.units[unitId], savepoint = api.editor.history.captureSavepoint(unitId)
      const settings = nativeDocumentReviewProtection(model)
      const assertCurrent = () => {
        secret.signal?.throwIfAborted()
        const latest = api.editor.history.captureSavepoint(unitId)
        if (api.isDisposed || api.isReadOnly || api.getDocumentModel(unitId) !== model || api.getDocumentRevision(unitId) !== revision
          || api.currentUserId !== userId || expectedUserId !== undefined && userId !== expectedUserId || api.editor.history.units[unitId] !== historyUnit || latest.generation !== savepoint.generation
          || latest.revision !== savepoint.revision || expectedRevision !== undefined && revision !== expectedRevision
          || expectedHistoryGeneration !== undefined && savepoint.generation !== expectedHistoryGeneration) {
          throw new Error('处理保护设置期间文档、用户、历史或编辑权限已改变。')
        }
        api.assertContentReadAllowed(unitId)
        const permission = { documentId: unitId, userId }
        assertDocumentPermission(model.permissionRules ?? [], permission, 'view')
        assertDocumentPermission(model.permissionRules ?? [], permission, 'edit')
      }
      assertCurrent()
      let next: NativeDocumentReviewProtection
      if (protect) {
        if (isDocumentReviewOnly(model)) return false
        if (hasEnforcedNativeDocumentProtection(settings)) throw new Error('此文档已有其他类型的编辑或格式保护。')
        const password = await prepareDocumentReviewProtectionPassword(client, secret.password, { unitId, revision, assertCurrent }, secret)
        next = { edit: 'trackedChanges', enforcement: '1', ...(settings?.formatting === undefined ? {} : { formatting: settings.formatting }), ...password }
      } else {
        if (!settings || !isDocumentReviewOnly(model)) return false
        if (!await verifyDocumentReviewProtectionPassword(client, settings, secret.password, { unitId, revision, assertCurrent }, secret)) {
          throw new Error('文档保护密码不正确。')
        }
        next = { edit: 'trackedChanges', enforcement: '0', ...(settings.formatting === undefined ? {} : { formatting: settings.formatting }) }
      }
      assertCurrent()
      return api.commitDocument(unitId, protect ? 'Restrict editing to tracked changes' : 'Stop review-only protection', candidate => {
        applyAuthorizedDocumentReviewProtection(candidate, settings, next)
      })
    }, { asynchronous: true })
}
