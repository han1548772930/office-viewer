import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { authorizeNativeWorkbookProtection } from '../features/sheet-protection/workbook-native-capabilities.ts'
import { prepareNativeWorkbookProtection } from '../features/sheet-protection/native-protection-update.ts'
import { takeSheetProtectionPassword } from './sheet-native-protection-commands.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'

export const WORKBOOK_NATIVE_PROTECTION_COMMANDS = { protect: 'sheet.command.protect-native-workbook', unprotect: 'sheet.command.unprotect-native-workbook', open: 'sheet.operation.open-native-workbook-protection' } as const
export interface WorkbookNativeProtectionInput { unitId: string; expectedRevision?: number }
/** ONLYOFFICE WBProtection.onWorkbookClick: protect structure using the workbook
 * credential. The independent revision and window settings remain intact. */
export function registerWorkbookNativeProtectionCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const registrations = [true, false].map(protect => api.registerCommand<WorkbookNativeProtectionInput, boolean>(
    protect ? WORKBOOK_NATIVE_PROTECTION_COMMANDS.protect : WORKBOOK_NATIVE_PROTECTION_COMMANDS.unprotect, async raw => {
      const secret = takeSheetProtectionPassword(raw), guard = workbookCommandGuard(raw)
      const { unitId, expectedRevision } = raw, workbook = api.getWorkbookModel(unitId)
      if (!workbook) throw new Error('保护工作簿不存在。')
      const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId, history = api.editor.history.captureSavepoint(unitId)
      const old = workbook.nativeProtection
      if (protect && old?.flags.structure) throw new Error('请先撤销现有工作簿结构保护。')
      if (!protect && !old?.flags.structure) return false
      const assertCurrent = () => {
        secret.signal?.throwIfAborted(); guard?.()
        if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || api.getWorkbookRevision(unitId) !== revision || api.currentUserId !== userId
          || api.editor.history.captureSavepoint(unitId).generation !== history.generation || expectedRevision !== undefined && expectedRevision !== revision) throw new Error('保护设置期间文档、用户或历史已改变。')
        if (protect) api.assertCanCreateProtection(unitId); else api.assertCanManageProtection(unitId)
      }
      assertCurrent()
      const protection = await prepareNativeWorkbookProtection(client, old, protect, secret.password, { unitId, revision, assertCurrent }, secret)
      assertCurrent()
      return api.commitWorkbook(unitId, protect ? '保护工作簿结构' : '撤销工作簿结构保护', candidate => {
        candidate.nativeProtection = protection
        if (candidate.metadata) candidate.metadata.structureProtected = protect
        authorizeNativeWorkbookProtection(candidate, old)
      }, { recalculate: false, expectedRevision: revision, expectedHistoryGeneration: history.generation, assertCurrent })
    }, { asynchronous: true }))
  return { dispose() { for (const registration of registrations) registration.dispose() } }
}
