import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewWorksheetProtection } from '../features/sheet-protection/range-protection.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'

/** Univer 1.6.3 sheet-bar entry points; content mutations retain their existing IDs. */
export const SHEET_TAB_UI_COMMANDS = Object.freeze({
  rename: 'sheet.operation.rename-sheet', removeConfirm: 'sheet.command.remove-sheet-confirm',
  showMenu: 'ui-sheet.command.show-menu-list', protect: 'sheet.command.add-range-protection-from-sheet-bar',
  unprotect: 'sheet.command.delete-worksheet-protection-from-sheet-bar',
  changeProtection: 'sheet.command.change-sheet-protection-from-sheet-bar',
  viewProtection: 'sheet.command.view-sheet-permission-from-sheet-bar',
})
export type SheetTabUiCommandId = typeof SHEET_TAB_UI_COMMANDS[keyof typeof SHEET_TAB_UI_COMMANDS]
export interface SheetTabUiInput {
  unitId?: string
  subUnitId?: string
  sheetId?: string
  /** Optional project bridge for selecting one workbench among multiple views. */
  hostId?: string
  expectedRevision?: number
  expectedHistoryGeneration?: number
  expectedUserId?: string
  host?: { unitId: string; sheetId: string }
}
export interface SheetTabUiRequest {
  commandId: SheetTabUiCommandId
  unitId: string
  sheetId: string
  source: WorkbookModel
  revision: number
  historyGeneration: number
  userId: string
  assertCurrent(): void
}
export interface SheetTabUiHostOptions {
  id: string
  active(): boolean
  focused(): boolean
  run(request: SheetTabUiRequest): boolean
}
interface SheetTabUiHost extends SheetTabUiHostOptions { unitId: string }
const hosts = new WeakMap<OfficeStudio, Set<SheetTabUiHost>>()
export function bindSheetTabUiHost(api: OfficeStudio, unitId: string, options: SheetTabUiHostOptions): Disposable {
  if (api.isDisposed || !unitId.trim() || !options.id.trim()) throw new Error('页签界面宿主无效。')
  const entries = hosts.get(api) ?? new Set<SheetTabUiHost>()
  if ([...entries].some(host => host.unitId === unitId && host.id === options.id)) throw new Error('页签界面宿主 ID 已注册。')
  const host = { ...options, unitId }; entries.add(host); hosts.set(api, entries)
  return { dispose() { entries.delete(host); if (!entries.size && hosts.get(api) === entries) hosts.delete(api) } }
}
export function clearSheetTabUiHosts(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) { hosts.delete(api); return }
  const entries = hosts.get(api)
  if (!entries) return
  for (const host of entries) if (host.unitId === unitId) entries.delete(host)
  if (!entries.size) hosts.delete(api)
}
export function isSheetTabUiCommand(id: string): id is SheetTabUiCommandId {
  return Object.values(SHEET_TAB_UI_COMMANDS).some(command => command === id)
}
/** A UI entry also observes the command that will eventually publish content. */
export function sheetTabUiContentCommand(id: SheetTabUiCommandId): string | undefined {
  if (id === SHEET_TAB_UI_COMMANDS.rename) return 'sheet.command.set-worksheet-name'
  if (id === SHEET_TAB_UI_COMMANDS.removeConfirm) return 'sheet.command.remove-sheet'
  if (id === SHEET_TAB_UI_COMMANDS.protect || id === SHEET_TAB_UI_COMMANDS.changeProtection) return 'sheet.command.add-worksheet-protection'
  if (id === SHEET_TAB_UI_COMMANDS.unprotect) return 'sheet.command.delete-worksheet-protection'
  if (id === SHEET_TAB_UI_COMMANDS.viewProtection) return 'sheet.operation.open-range-protection'
}
export function sheetTabUiInput(raw: unknown): SheetTabUiInput {
  if (raw === undefined) return {}
  if (!raw || typeof raw !== 'object' || Array.isArray(raw) || ![Object.prototype, null].includes(Object.getPrototypeOf(raw))
    || Object.getOwnPropertySymbols(raw).length || Object.values(Object.getOwnPropertyDescriptors(raw)).some(field => !('value' in field))) {
    throw new TypeError('页签界面命令参数必须是普通数据对象。')
  }
  workbookCommandParamsSignature(raw)
  const input = raw as SheetTabUiInput
  for (const key of ['unitId', 'subUnitId', 'sheetId', 'hostId', 'expectedUserId'] as const) {
    if (input[key] !== undefined && (typeof input[key] !== 'string' || !input[key]!.trim())) throw new TypeError(`页签界面 ${key} 参数无效。`)
  }
  for (const key of ['expectedRevision', 'expectedHistoryGeneration'] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new RangeError(`页签界面 ${key} 参数无效。`)
  }
  if (input.subUnitId !== undefined && input.sheetId !== undefined && input.subUnitId !== input.sheetId) throw new TypeError('页签界面的工作表目标不一致。')
  if (input.host !== undefined && (!input.host || typeof input.host !== 'object' || Array.isArray(input.host)
    || typeof input.host.unitId !== 'string' || !input.host.unitId.trim() || typeof input.host.sheetId !== 'string' || !input.host.sheetId.trim())) {
    throw new TypeError('页签界面的工作簿宿主无效。')
  }
  return input
}
function resolveHost(api: OfficeStudio, unitId: string, input: SheetTabUiInput): SheetTabUiHost | undefined {
  const entries = [...hosts.get(api) ?? []].filter(host => host.unitId === unitId && host.active())
  if (input.hostId !== undefined) return entries.find(host => host.id === input.hostId)
  if (entries.length === 1) return entries[0]
  const focused = entries.filter(host => host.focused())
  return focused.length === 1 ? focused[0] : undefined
}
function captureTarget(api: OfficeStudio, commandId: string, raw: unknown) {
  if (!isSheetTabUiCommand(commandId)) return
  const input = sheetTabUiInput(raw), unitId = input.unitId ?? api.activeWorkbookId, source = unitId && api.getWorkbookModel(unitId)
  if (!source) return
  const sheetId = input.subUnitId ?? input.sheetId ?? source.activeSheetId, sheet = source.sheets.find(item => item.id === sheetId)
  if (!sheet) return
  const revision = api.getWorkbookRevision(unitId), historyGeneration = api.editor.history.captureSavepoint(unitId).generation,
    history = api.editor.history.units[unitId], userId = api.currentUserId, activeId = api.activeWorkbookId,
    kind = api.editor.state.activeKind, navigation = api.workbenchNavigationGeneration, owner = resolveHost(api, unitId, input),
    signature = workbookCommandParamsSignature(raw), guard = workbookCommandGuard(raw)
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
    || input.expectedUserId !== undefined && input.expectedUserId !== userId
    || input.host !== undefined && (input.host.unitId !== unitId || input.host.sheetId !== source.activeSheetId)) throw new RangeError('页签界面命令的工作簿、用户或版本已更改。')
  return { unitId, sheetId, source, owner, commandId, revision, historyGeneration, userId, assertCurrent() {
    const latest = sheetTabUiInput(raw)
    guard?.()
    if (api.isDisposed || api.getWorkbookModel(unitId) !== source || api.getWorkbookRevision(unitId) !== revision
      || api.editor.history.units[unitId] !== history || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration
      || api.currentUserId !== userId || api.activeWorkbookId !== activeId || api.editor.state.activeKind !== kind
      || api.workbenchNavigationGeneration !== navigation || source.sheets.find(item => item.id === sheetId) !== sheet
      || (latest.unitId ?? api.activeWorkbookId) !== unitId || (latest.subUnitId ?? latest.sheetId ?? source.activeSheetId) !== sheetId
      || resolveHost(api, unitId, latest) !== owner || workbookCommandParamsSignature(raw) !== signature) throw new RangeError('页签界面命令的参数、内容、用户或工作台已更改。')
  } }
}
export function captureSheetTabUiCommandTarget(api: OfficeStudio, commandId: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined { return captureTarget(api, commandId, raw) }
export function registerSheetTabUiCommands(api: OfficeStudio): Disposable {
  const registrations = Object.values(SHEET_TAB_UI_COMMANDS).map(commandId => api.registerCommand<SheetTabUiInput | undefined, boolean>(commandId, raw => {
    const target = captureTarget(api, commandId, raw)
    if (!target?.owner || api.activeWorkbookId !== target.unitId || api.editor.state.activeKind !== 'workbook') return false
    target.assertCurrent()
    const sheet = target.source.sheets.find(item => item.id === target.sheetId)!,
      viewOnly = commandId === SHEET_TAB_UI_COMMANDS.viewProtection || commandId === SHEET_TAB_UI_COMMANDS.showMenu,
      contentCommand = sheetTabUiContentCommand(commandId)
    if (contentCommand && api.getCommandDisabledReasons(contentCommand, target.unitId).length) return false
    if (!canViewWorksheetProtection(sheet, target.userId)) return false
    if (!viewOnly && (api.isReadOnly || !canEditWorksheetProtection(sheet, target.userId))) return false
    if ([SHEET_TAB_UI_COMMANDS.rename, SHEET_TAB_UI_COMMANDS.removeConfirm].some(id => id === commandId)
      && target.source.nativeProtection?.flags.structure) return false
    if (commandId === SHEET_TAB_UI_COMMANDS.removeConfirm && (target.source.sheets.filter(item => item.visible !== false).length <= 1
      || !canEditProtectedRanges(sheet, [{ startRow: 0, startCol: 0, endRow: (sheet.rowCount ?? 1_048_576) - 1,
        endCol: (sheet.columnCount ?? 16_384) - 1 }], target.userId))) return false
    if ([SHEET_TAB_UI_COMMANDS.protect, SHEET_TAB_UI_COMMANDS.unprotect, SHEET_TAB_UI_COMMANDS.changeProtection].some(id => id === commandId)) {
      const permissions = api.getWorkbookProtectionPermissions(target.unitId)
      if (!permissions[commandId === SHEET_TAB_UI_COMMANDS.protect ? 'createProtect' : 'manageProtect']
        || commandId === SHEET_TAB_UI_COMMANDS.protect && sheet.worksheetProtection
        || commandId !== SHEET_TAB_UI_COMMANDS.protect && (!sheet.worksheetProtection || sheet.worksheetProtection.ownerUserId !== target.userId)) return false
    }
    target.assertCurrent()
    return target.owner.run({ commandId, unitId: target.unitId, sheetId: target.sheetId, source: target.source, revision: target.revision,
      historyGeneration: target.historyGeneration, userId: target.userId, assertCurrent: target.assertCurrent })
  }))
  return { dispose() { registrations.forEach(registration => registration.dispose()); clearSheetTabUiHosts(api) } }
}
