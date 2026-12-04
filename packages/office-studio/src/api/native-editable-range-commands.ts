import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { cloneModel } from '../domain/serialization.ts'
import { nativeEditableRangeName } from '../domain/sheet-native-editable-ranges.ts'
import { authorizeNativeEditableRangeChange } from '../features/sheet-protection/sheet-native-capabilities.ts'
import type { NativeEditableRangeSessions } from '../features/sheet-protection/sheet-native-editable-range-access.ts'
import { prepareNativeEditableRangeChange, verifyNativeEditableRange, type NativeEditableRangeChange } from '../features/sheet-protection/native-editable-range-update.ts'
import { takeSheetProtectionPassword } from './sheet-native-protection-commands.ts'
import { workbookCommandGuard } from './workbook-command-guards.ts'

export const NATIVE_EDITABLE_RANGE_COMMANDS = {
  change: 'sheet.command.change-native-editable-range', unlock: 'sheet.operation.unlock-native-editable-range',
  open: 'sheet.operation.open-native-editable-ranges',
} as const

interface RangeOwner { unitId: string; sheetId: string; expectedRevision?: number }
export interface NativeEditableRangeCommandInput extends RangeOwner { change: NativeEditableRangeChange }
export interface NativeEditableRangeUnlockInput extends RangeOwner { name: string }

export function registerNativeEditableRangeCommands(api: OfficeStudio, client: OfficeComputeClient, sessions: NativeEditableRangeSessions): Disposable {
  const capture = (input: RangeOwner) => {
    const secret = takeSheetProtectionPassword(input), guard = workbookCommandGuard(input)
    const { unitId, sheetId, expectedRevision } = input, workbook = api.getWorkbookModel(unitId)
    const sheet = workbook?.sheets.find(item => item.id === sheetId)
    if (!sheet) throw new Error('可编辑区域所属工作表不存在。')
    const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId, history = api.editor.history.captureSavepoint(unitId)
    const permission = api.getWorkbookProtectionPermissionGeneration(unitId)
    const assertCurrent = () => {
      secret.signal?.throwIfAborted(); guard?.()
      if (api.isDisposed || api.getWorkbookModel(unitId) !== workbook || api.getWorkbookRevision(unitId) !== revision
        || (expectedRevision !== undefined && expectedRevision !== revision) || api.currentUserId !== userId
        || api.editor.history.captureSavepoint(unitId).generation !== history.generation
        || api.getWorkbookProtectionPermissionGeneration(unitId) !== permission) throw new Error('可编辑区域所在的文档、用户或权限已变化。')
      if (api.isReadOnly) throw new Error('当前工作簿处于只读模式。')
      api.assertCanViewWorksheet(unitId, sheetId); api.assertCanEditWorksheet(unitId, sheetId)
    }
    return { sheet, unitId, sheetId, revision, userId, history, assertCurrent, secret }
  }
  const change = api.registerCommand<NativeEditableRangeCommandInput, boolean>(NATIVE_EDITABLE_RANGE_COMMANDS.change, async input => {
    const captured = capture(input), { sheet, unitId, sheetId, revision, history, secret } = captured
    const draft = cloneModel(input.change)
    const assertCurrent = () => {
      captured.assertCurrent()
      if (draft.kind === 'remove' || draft.previousName !== undefined) api.assertCanManageProtection(unitId, sheetId)
      else api.assertCanCreateProtection(unitId, sheetId)
    }
    const ranges = await prepareNativeEditableRangeChange(client, sheet, draft, secret.password, { unitId, revision, assertCurrent }, secret)
    const oldName = draft.kind === 'remove' ? draft.name : draft.previousName
    const nextName = draft.kind === 'save' ? draft.name.trim() : undefined
    const relevant = (name: string, target?: string) => target !== undefined && nativeEditableRangeName(name) === nativeEditableRangeName(target)
    const checkRanges = () => {
      assertCurrent()
      for (const rule of [...(sheet.nativeEditableRanges ?? []).filter(rule => relevant(rule.name, oldName)), ...ranges.filter(rule => relevant(rule.name, nextName))]) {
        for (const range of rule.ranges) { api.assertCanViewRange(unitId, sheetId, range); api.assertCanEditRange(unitId, sheetId, range) }
      }
    }
    checkRanges()
    return api.commitWorkbook(unitId, '配置可编辑区域', candidate => {
      candidate.sheets.find(item => item.id === sheetId)!.nativeEditableRanges = ranges
      authorizeNativeEditableRangeChange(candidate, sheet)
    }, { expectedRevision: revision, expectedHistoryGeneration: history.generation, recalculate: false, assertCurrent: checkRanges })
  }, { asynchronous: true })
  const unlock = api.registerCommand<NativeEditableRangeUnlockInput, boolean>(NATIVE_EDITABLE_RANGE_COMMANDS.unlock, async input => {
    const { sheet, unitId, revision, userId, assertCurrent, secret } = capture(input)
    const rule = await verifyNativeEditableRange(client, sheet, input.name, secret.password, { unitId, revision, assertCurrent }, secret)
    for (const range of rule.ranges) api.assertCanViewRange(unitId, sheet.id, range)
    sessions.grant(unitId, userId, sheet, rule)
    return true
  }, { asynchronous: true })
  return { dispose() { change.dispose(); unlock.dispose() } }
}
