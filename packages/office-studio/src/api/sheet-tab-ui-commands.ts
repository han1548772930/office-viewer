import { sheetProtectionList } from '../features/sheet-protection/sheet-protection-list.ts'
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
export const SHEET_PERMISSION_OPEN_PANEL = 'sheet-permission.operation.openPanel' as const
export interface SheetPermissionRuleRef {
  id: string
  permissionId: string
  unitId?: string
  subUnitId?: string
}
export interface SheetPermissionPanelInput extends SheetTabUiInput {
  showDetail?: boolean
  fromSheetBar?: boolean
  /** Existing rules are resolved from the workbook, including their ranges and principals. */
  rule?: SheetPermissionRuleRef
  oldRule?: SheetPermissionRuleRef
}
export interface SheetPermissionPanelRequest {
  sheetId: string
  mode: 'list' | 'worksheet' | 'range'
  ruleId?: string
  assertCurrent(): void
}
export interface SheetTabUiHostOptions {
  permissionSelectionKey?(): string
  openPermissionPanel?(request: SheetPermissionPanelRequest): boolean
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
export function sheetPermissionPanelInput(raw: unknown): SheetPermissionPanelInput {
  const input = sheetTabUiInput(raw) as SheetPermissionPanelInput
  for (const key of ['showDetail', 'fromSheetBar'] as const) {
    if (input[key] !== undefined && typeof input[key] !== 'boolean') throw new TypeError('保护侧栏显示参数无效。')
  }
  for (const rule of [input.rule, input.oldRule]) {
    if (rule === undefined) continue
    if (!rule || typeof rule !== 'object' || Array.isArray(rule) || ![Object.prototype, null].includes(Object.getPrototypeOf(rule))
      || Object.values(Object.getOwnPropertyDescriptors(rule)).some(field => !('value' in field) || !field.enumerable)
      || [rule.id, rule.permissionId].some(id => typeof id !== 'string' || !id.trim())
      || [rule.unitId, rule.subUnitId].some(id => id !== undefined && (typeof id !== 'string' || !id.trim()))) {
      throw new TypeError('保护侧栏需要有效的规则与权限标识。')
    }
  }
  if (input.oldRule && (!input.rule || input.oldRule.id !== input.rule.id || input.oldRule.permissionId !== input.rule.permissionId)) {
    throw new TypeError('保护侧栏的原规则与目标不一致。')
  }
  return input
}

function capturePermissionPanel(api: OfficeStudio, raw: unknown) {
  const input = sheetPermissionPanelInput(raw)
  const target = captureTarget(api, SHEET_TAB_UI_COMMANDS.viewProtection, raw)
  const key = target?.owner?.permissionSelectionKey?.(), signature = workbookCommandParamsSignature(raw)
  const resolve = (): Omit<SheetPermissionPanelRequest, 'assertCurrent'> | undefined => {
    if (!target?.owner?.openPermissionPanel || api.activeWorkbookId !== target.unitId || api.editor.state.activeKind !== 'workbook'
      || target.sheetId !== target.source.activeSheetId) return
    const { unitId, sheetId, source, userId } = target
    const sheet = source.sheets.find(candidate => candidate.id === sheetId)
    const locked = (id: string) => api.getCommandDisabledReasons(id, unitId).length > 0
    if (!sheet || sheet.visible === false || !canViewWorksheetProtection(sheet, userId)
      || locked(SHEET_PERMISSION_OPEN_PANEL) || locked('sheet.operation.open-range-protection')) return
    for (const rule of [input.rule, input.oldRule]) {
      if (rule && (rule.unitId !== undefined && rule.unitId !== unitId || rule.subUnitId !== undefined && rule.subUnitId !== sheetId)) return
    }
    try { api.assertCanViewWorksheet(unitId, sheetId) } catch { return }
    if (input.showDetail === false) return { sheetId, mode: 'list' }
    if (input.rule) {
      const entry = sheetProtectionList([sheet], sheetId, false, userId, (id, ranges) => {
        try { for (const range of ranges) api.assertCanViewRange(unitId, id, range); return true } catch { return false }
      }).find(item => item.ruleId === input.rule!.id && item.permissionId === input.rule!.permissionId)
      if (!entry) return
      return { sheetId, mode: entry.kind, ruleId: entry.ruleId }
    }
    if (api.isReadOnly || !api.getWorkbookProtectionPermissions(unitId).createProtect || !canEditWorksheetProtection(sheet, userId)) return
    try { api.assertCanCreateProtection(unitId, sheetId) } catch { return }
    if (input.fromSheetBar) {
      if (sheet.worksheetProtection || locked('sheet.command.add-worksheet-protection')) return
      return { sheetId, mode: 'worksheet' }
    }
    if (!locked('sheet.command.set-range-protection')) return { sheetId, mode: 'range' }
  }
  const panel = resolve()
  return { unitId: target?.unitId, owner: target?.owner, panel, assertCurrent() {
    sheetPermissionPanelInput(raw)
    target?.assertCurrent()
    if (workbookCommandParamsSignature(raw) !== signature || target?.owner?.permissionSelectionKey?.() !== key
      || !target && captureTarget(api, SHEET_TAB_UI_COMMANDS.viewProtection, raw)
      || workbookCommandParamsSignature(resolve()) !== workbookCommandParamsSignature(panel)) {
      throw new RangeError('保护侧栏的目标、权限或选区已更改。')
    }
    target?.assertCurrent()
  } }
}
export function captureSheetTabUiCommandTarget(api: OfficeStudio, commandId: string, raw: unknown):
  { unitId: string | undefined; assertCurrent(): void } | undefined {
    return commandId === SHEET_PERMISSION_OPEN_PANEL ? capturePermissionPanel(api, raw) : captureTarget(api, commandId, raw)
  }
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
  registrations.push(api.registerCommand<SheetPermissionPanelInput | undefined, boolean>(SHEET_PERMISSION_OPEN_PANEL, raw => {
    const target = capturePermissionPanel(api, raw)
    if (!target.owner?.openPermissionPanel || !target.panel) return false
    target.assertCurrent()
    return target.owner.openPermissionPanel({ ...target.panel, assertCurrent: target.assertCurrent })
  }, { asynchronous: false }))
  return { dispose() { registrations.forEach(registration => registration.dispose()); clearSheetTabUiHosts(api) } }
}
