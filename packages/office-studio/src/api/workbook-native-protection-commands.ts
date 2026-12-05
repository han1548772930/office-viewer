import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { authorizeNativeWorkbookProtection } from '../features/sheet-protection/workbook-native-capabilities.ts'
import { prepareNativeWorkbookProtection } from '../features/sheet-protection/native-protection-update.ts'
import { takeSheetProtectionPassword } from './sheet-native-protection-commands.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'
import type { NativeWorkbookProtectionTarget } from '../domain/workbook-native-protection.ts'

export const WORKBOOK_NATIVE_PROTECTION_COMMANDS = { protect: 'sheet.command.protect-native-workbook', unprotect: 'sheet.command.unprotect-native-workbook', open: 'sheet.operation.open-native-workbook-protection' } as const
export interface WorkbookNativeProtectionInput { unitId: string; expectedRevision?: number; target?: NativeWorkbookProtectionTarget }
/** ONLYOFFICE WBProtection.onWorkbookClick and Asc.ucb (sdk-all.js:10038-10059):
 * structure/windows share the workbook credential; revisions have their own. */
export function registerWorkbookNativeProtectionCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const registrations = [true, false].map(protect => api.registerCommand<WorkbookNativeProtectionInput, boolean>(
    protect ? WORKBOOK_NATIVE_PROTECTION_COMMANDS.protect : WORKBOOK_NATIVE_PROTECTION_COMMANDS.unprotect, async raw => {
      const secret = takeSheetProtectionPassword(raw), guard = workbookCommandGuard(raw)
      const { unitId, expectedRevision } = raw, workbook = api.getWorkbookModel(unitId)
      const target = raw.target ?? 'structure'
      if (!['structure', 'windows', 'revisions'].includes(target)) throw new TypeError('工作簿保护类型无效。')
      if (!workbook) throw new Error('保护工作簿不存在。')
      const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId, history = api.editor.history.captureSavepoint(unitId)
      const old = workbook.nativeProtection
      if (protect && old?.flags[target]) throw new Error('请先撤销此类型的工作簿保护。')
      if (!protect && !old?.flags[target]) return false
      const assertCurrent = () => {
        secret.signal?.throwIfAborted(); guard?.()
        if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || api.getWorkbookRevision(unitId) !== revision || api.currentUserId !== userId
          || api.editor.history.captureSavepoint(unitId).generation !== history.generation || expectedRevision !== undefined && expectedRevision !== revision) throw new Error('保护设置期间文档、用户或历史已改变。')
        if (protect) api.assertCanCreateProtection(unitId); else api.assertCanManageProtection(unitId)
      }
      assertCurrent()
      const protection = await prepareNativeWorkbookProtection(client, old, protect, secret.password, { unitId, revision, assertCurrent }, secret, target)
      assertCurrent()
      const label = { structure: '工作簿结构', windows: '工作簿窗口', revisions: '工作簿修订' }[target]
      return api.commitWorkbook(unitId, `${protect ? '保护' : '撤销保护：'}${label}`, candidate => {
        candidate.nativeProtection = protection
        if (target === 'structure' && candidate.metadata) candidate.metadata.structureProtected = protect
        authorizeNativeWorkbookProtection(candidate, old)
      }, { recalculate: false, expectedRevision: revision, expectedHistoryGeneration: history.generation, assertCurrent })
    }, { asynchronous: true }))
  return { dispose() { for (const registration of registrations) registration.dispose() } }
}
