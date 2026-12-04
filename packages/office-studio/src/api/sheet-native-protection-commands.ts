import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { normalizeNativeSheetProtection, type NativeSheetProtection } from '../domain/sheet-native-protection.ts'
import { authorizeNativeProtectionChange } from '../features/sheet-protection/sheet-native-capabilities.ts'
import { validateSheetPassword, type SheetNativePasswordRuntime } from '../features/sheet-protection/sheet-native-password.ts'
import { prepareNativeSheetProtection } from '../features/sheet-protection/native-protection-update.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'

export const SHEET_NATIVE_PROTECTION_COMMANDS = { protect: 'sheet.command.protect-native-sheet', unprotect: 'sheet.command.unprotect-native-sheet', open: 'sheet.operation.open-native-protection' } as const
export interface SheetNativeProtectionInput { unitId: string; sheetId: string; flags?: NativeSheetProtection['flags']; expectedRevision?: number }
const secrets = new WeakMap<object, SheetNativePasswordRuntime & { password: string }>()
/** Credentials stay outside command events, snapshots and undo records. */
export function withSheetProtectionPassword<T extends object>(input: T, password: string, runtime: SheetNativePasswordRuntime = {}): T {
  validateSheetPassword(password); secrets.set(input, { ...runtime, password }); return input
}
export function takeSheetProtectionPassword(input: object): SheetNativePasswordRuntime & { password: string } {
  const secret = secrets.get(input) ?? { password: '' }; secrets.delete(input); return secret
}
export function registerSheetNativeProtectionCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const registrations = [true, false].map(protect => api.registerCommand<SheetNativeProtectionInput, boolean>(
    protect ? SHEET_NATIVE_PROTECTION_COMMANDS.protect : SHEET_NATIVE_PROTECTION_COMMANDS.unprotect, async raw => {
      const secret = takeSheetProtectionPassword(raw)
      const { unitId, sheetId, expectedRevision } = raw, guard = workbookCommandGuard(raw)
      const workbook = api.getWorkbookModel(unitId), sheet = workbook?.sheets.find(item => item.id === sheetId)
      if (!workbook || !sheet) throw new Error('保护工作表不存在。')
      const authoredFlags = raw.flags === undefined ? {} : normalizeNativeSheetProtection({ version: 1, flags: raw.flags }).flags
      const flags = protect ? { objects: true, scenarios: true, ...authoredFlags, sheet: true } : undefined
      const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId, history = api.editor.history.captureSavepoint(unitId)
      const old = sheet.nativeProtection
      if (protect && old?.flags.sheet === true) throw new Error('请先撤销现有工作表保护。')
      if (!protect && old === undefined) return false
      const assertCurrent = () => {
        secret.signal?.throwIfAborted(); guard?.()
        if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || api.getWorkbookRevision(unitId) !== revision || api.currentUserId !== userId
          || api.editor.history.captureSavepoint(unitId).generation !== history.generation || expectedRevision !== undefined && expectedRevision !== revision) throw new Error('保护设置期间文档、用户或历史已改变。')
        if (protect) api.assertCanCreateProtection(unitId, sheetId); else api.assertCanManageProtection(unitId, sheetId)
        api.assertCanEditWorksheet(unitId, sheetId)
      }
      assertCurrent()
      const protection = await prepareNativeSheetProtection(client, old, protect, secret.password, flags, { unitId, revision, assertCurrent }, secret)
      assertCurrent()
      return api.commitWorkbook(unitId, protect ? '保护工作表' : '撤销工作表保护', candidate => {
        const target = candidate.sheets.find(item => item.id === sheetId)!
        if (protection) target.nativeProtection = protection; else delete target.nativeProtection
        authorizeNativeProtectionChange(candidate, sheetId, old)
      }, { recalculate: false, expectedRevision: revision, expectedHistoryGeneration: history.generation, assertCurrent })
    }, { asynchronous: true }))
  return { dispose() { for (const registration of registrations) registration.dispose() } }
}
