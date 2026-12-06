import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { authorizeNativeWorkbookProtection } from '../features/sheet-protection/workbook-native-capabilities.ts'
import { prepareNativeWorkbookProtection } from '../features/sheet-protection/native-protection-update.ts'
import { takeSheetProtectionPassword } from './sheet-native-protection-commands.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'
import type { NativeWorkbookProtectionTarget } from '../domain/workbook-native-protection.ts'
import { normalizeNativeWorkbookWindows, type NativeWorkbookWindow } from '../domain/workbook-views.ts'
import { applyWorkbookWindows } from '../features/sheet-protection/workbook-window-settings.ts'

export const WORKBOOK_NATIVE_PROTECTION_COMMANDS = { protect: 'sheet.command.protect-native-workbook', unprotect: 'sheet.command.unprotect-native-workbook', open: 'sheet.operation.open-native-workbook-protection' } as const
export const WORKBOOK_WINDOW_COMMANDS = {
  set: 'sheet.command.set-workbook-windows',
  open: 'sheet.operation.open-workbook-windows',
} as const
export interface WorkbookNativeProtectionInput { unitId: string; expectedRevision?: number; target?: NativeWorkbookProtectionTarget }
export interface WorkbookWindowsInput {
  unitId: string
  windows: readonly NativeWorkbookWindow[]
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedUserId?: string
}
export function workbookWindowsCommandInput(raw: unknown): WorkbookWindowsInput {
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length
    || Object.values(Object.getOwnPropertyDescriptors(raw)).some(field => !field.enumerable || !('value' in field))) {
    throw new TypeError('窗口设置的命令参数必须是普通数据。')
  }
  const input = raw as WorkbookWindowsInput
  if (typeof input.unitId !== 'string' || !input.unitId || input.unitId.length > 4096
    || (input.expectedUserId !== undefined && (typeof input.expectedUserId !== 'string' || !input.expectedUserId))
    || [input.expectedRevision, input.expectedHistoryGeneration].some(value => value !== undefined && (!Number.isSafeInteger(value) || value < 0))) {
    throw new TypeError('窗口设置的工作簿、用户或版本标识无效。')
  }
  return { unitId: input.unitId, windows: normalizeNativeWorkbookWindows(input.windows),
    expectedRevision: input.expectedRevision, expectedHistoryGeneration: input.expectedHistoryGeneration, expectedUserId: input.expectedUserId }
}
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
  registrations.push(api.registerCommand<WorkbookWindowsInput, boolean>(WORKBOOK_WINDOW_COMMANDS.set, raw => {
    const input = workbookWindowsCommandInput(raw)
    const workbook = api.getWorkbookModel(input.unitId)
    if (!workbook) throw new Error('窗口设置的工作簿不存在。')
    const revision = api.getWorkbookRevision(input.unitId), generation = api.editor.history.captureSavepoint(input.unitId).generation
    const userId = input.expectedUserId ?? api.currentUserId, host = workbookCommandGuard(raw)
    const assertCurrent = () => {
      host?.()
      if (api.getWorkbookModel(input.unitId) !== workbook || api.getWorkbookRevision(input.unitId) !== revision
        || api.editor.history.captureSavepoint(input.unitId).generation !== generation || api.currentUserId !== userId
        || (input.expectedRevision !== undefined && input.expectedRevision !== revision)
        || (input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== generation)) {
        throw new Error('窗口设置期间工作簿、用户或历史已更改。')
      }
      for (const sheet of workbook.sheets) api.assertCanViewWorksheet(input.unitId, sheet.id)
      api.assertCanEditWorksheet(input.unitId, workbook.activeSheetId)
      if (workbook.nativeProtection?.flags.windows) throw new Error('工作簿窗口已保护，请先撤销窗口保护。')
    }
    assertCurrent()
    return api.commitWorkbook(input.unitId, '设置工作簿窗口', candidate => { applyWorkbookWindows(candidate, input.windows) },
      { recalculate: false, expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent })
  }))
  return { dispose() { for (const registration of registrations) registration.dispose() } }
}
