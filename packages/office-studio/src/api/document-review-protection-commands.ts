import type { OfficeComputeClient } from '../compute/client'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { applyAuthorizedDocumentReviewProtection, DOCUMENT_PROTECTION_MODES, hasEnforcedNativeDocumentProtection, isDocumentReviewOnly,
  nativeDocumentReviewProtection, type DocumentProtectionMode, type NativeDocumentReviewProtection } from '../features/document/model/document-review-protection'
import { prepareDocumentReviewProtectionPassword, validateDocumentReviewPassword, verifyDocumentReviewProtectionPassword,
  type DocumentReviewProtectionRuntime } from '../features/document/services/document-review-password'
import type { DocumentReviewExecutionContext } from './document-revision-commands'
import type { OfficeStudio } from './office-studio'

export const DOCUMENT_REVIEW_PROTECTION_COMMANDS = {
  protect: 'doc.command.protect-review-only', unprotect: 'doc.command.unprotect-review-only',
  protectEditing: 'doc.command.protect-document-editing', unprotectEditing: 'doc.command.unprotect-document-editing',
} as const
export interface DocumentReviewProtectionCommandContext extends DocumentReviewExecutionContext { expectedUserId?: string }
export interface DocumentProtectionCommandInput extends DocumentReviewProtectionCommandContext { mode?: DocumentProtectionMode }
const secrets = new WeakMap<object, DocumentReviewProtectionRuntime & { password: string }>()

/** Do not put plaintext passwords in command parameters, events or history. */
export function withDocumentReviewPassword<T extends object>(input: T, password: string, runtime: DocumentReviewProtectionRuntime = {}): T {
  validateDocumentReviewPassword(password)
  secrets.set(input, { ...runtime, password })
  return input
}

/** Apply a native Word editing mode and optional password, checking the same
 * document, user and history again after the existing password Worker returns. */
export function registerDocumentReviewProtectionCommands(api: OfficeStudio, client: OfficeComputeClient): void {
  const register = (id: string, protect: boolean, reviewOnly: boolean) =>
    api.registerCommand<DocumentProtectionCommandInput, boolean>(id, async input => {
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
        const mode = reviewOnly ? 'trackedChanges' : input.mode
        if (!mode || !DOCUMENT_PROTECTION_MODES.includes(mode)) throw new TypeError('文档保护模式无效。')
        if (hasEnforcedNativeDocumentProtection(settings)) {
          if (settings?.edit === mode) return false
          throw new Error('请先解除当前的文档保护。')
        }
        const password = await prepareDocumentReviewProtectionPassword(client, secret.password, { unitId, revision, assertCurrent }, secret)
        next = { edit: mode, enforcement: '1', ...(settings?.formatting === undefined ? {} : { formatting: settings.formatting }), ...password }
      } else {
        if (!settings || !hasEnforcedNativeDocumentProtection(settings) || reviewOnly && !isDocumentReviewOnly(model)) return false
        if (!await verifyDocumentReviewProtectionPassword(client, settings, secret.password, { unitId, revision, assertCurrent }, secret)) {
          throw new Error('文档保护密码不正确。')
        }
        next = { enforcement: '0', ...(settings.edit === undefined ? {} : { edit: settings.edit }), ...(settings.formatting === undefined ? {} : { formatting: settings.formatting }) }
      }
      assertCurrent()
      return api.commitDocument(unitId, protect ? 'Protect document editing' : 'Stop document editing protection', candidate => {
        applyAuthorizedDocumentReviewProtection(candidate, settings, next)
      })
    }, { asynchronous: true })
  register(DOCUMENT_REVIEW_PROTECTION_COMMANDS.protect, true, true)
  register(DOCUMENT_REVIEW_PROTECTION_COMMANDS.unprotect, false, true)
  register(DOCUMENT_REVIEW_PROTECTION_COMMANDS.protectEditing, true, false)
  register(DOCUMENT_REVIEW_PROTECTION_COMMANDS.unprotectEditing, false, false)
}
