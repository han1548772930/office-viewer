import { SHEET_SET_PROTECTION_COMMAND, replaceSheetProtection, type SheetProtectionRule } from '../../features/sheet-protection/sheet-protection-replacement.ts'
import { NATIVE_EDITABLE_RANGE_COMMANDS } from '../../api/native-editable-range-commands.ts'
import { prepareNativeEditableRangeChange, verifyNativeEditableRange, type NativeEditableRangeChange } from '../../features/sheet-protection/native-editable-range-update.ts'
import type { NativeEditableRangeSessions } from '../../features/sheet-protection/sheet-native-editable-range-access.ts'
import { effectiveNativeEditableRanges, nativeEditableRangeName } from '../../domain/sheet-native-editable-ranges.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { captureSheetProtectionDirectory } from '../../features/sheet-protection/sheet-protection-directory.ts'
import { createBlankWorkbook, type SheetRangeProtectionRule, type SheetWorksheetProtectionRule, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { applyExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { OfficeComputeClient } from '../../compute/client.ts'
import { SHEET_NATIVE_PROTECTION_COMMANDS, withSheetProtectionPassword } from '../../api/sheet-native-protection-commands.ts'
import { WORKBOOK_NATIVE_PROTECTION_COMMANDS, WORKBOOK_WINDOW_COMMANDS } from '../../api/workbook-native-protection-commands.ts'
import type { NativeWorkbookWindow } from '../../domain/workbook-views.ts'
import { applyWorkbookWindows } from '../../features/sheet-protection/workbook-window-settings.ts'
import type { NativeSheetProtection } from '../../domain/sheet-native-protection.ts'
import type { NativeWorkbookProtectionTarget } from '../../domain/workbook-native-protection.ts'
import { prepareNativeSheetProtection, prepareNativeWorkbookProtection } from '../../features/sheet-protection/native-protection-update.ts'
import { authorizeNativeEditableRangeChange, authorizeNativeProtectionChange, assertNativeWorkbookChanges } from '../../features/sheet-protection/sheet-native-capabilities.ts'
import { authorizeNativeWorkbookProtection } from '../../features/sheet-protection/workbook-native-capabilities.ts'
import { assertRangeProtectionChanges, assertWorksheetProtectionChanges, canEditProtectedRanges, canEditWorksheetProtection, canViewProtectedRanges, canViewWorksheetProtection, removeSheetRangeProtectionRule,
  setSheetRangeProtectionRule, setWorksheetProtectionRule } from '../../features/sheet-protection/range-protection.ts'

export interface SheetProtectionUiContext {
  studio(): OfficeStudio | undefined
  workbookId(): string
  sheetId(): string
  active(): boolean
}

export interface SheetProtectionStandaloneContext {
  workbook(): ExcelWorkbookView
  userId(): string
  region(): string
  nativeEditableRangeSessions?: NativeEditableRangeSessions
  commit(candidate: WorkbookModel, owner: { current(): boolean; sameTarget(): boolean }): boolean
}

/** Capture a dialog target once. A reused ID cannot turn an old draft into a new document's rule. */
export function captureSheetProtectionUiHost(context: SheetProtectionUiContext, standalone?: SheetProtectionStandaloneContext) {
  const studio = context.studio(), unitId = context.workbookId(), sheetId = context.sheetId()
  const view = !studio ? standalone?.workbook() : undefined
  const model = studio ? studio.getWorkbookModel(unitId) : view
    ? applyExcelWorkbookView({ ...createBlankWorkbook(), id: unitId }, view, standalone!.region()) : undefined
  const sheet = model?.sheets.find(item => item.id === sheetId)
  if (!model || !sheet || studio?.isDisposed || !context.active()) return undefined
  const activeSheetId = model.activeSheetId
  const standaloneActiveSheetId = view?.activeSheetId
  const userId = studio?.currentUserId ?? standalone?.userId() ?? 'local-user', revision = studio?.getWorkbookRevision(unitId)
  const historyGeneration = studio?.editor.history.captureSavepoint(unitId).generation
  const permissionGeneration = studio?.getWorkbookProtectionPermissionGeneration(unitId)
  const directory = captureSheetProtectionDirectory(studio, unitId)
  const signature = view ? JSON.stringify(view) : undefined
  let publishedModel: WorkbookModel | undefined
  let revoked = false
  const sameTarget = () => !revoked && directory.current() && context.active() && context.studio() === studio
    && context.workbookId() === unitId && context.sheetId() === sheetId
    && (studio ? !studio.isDisposed && studio.currentUserId === userId && studio.activeWorkbookId === unitId
      && studio.editor.state.activeKind === 'workbook' && studio.getWorkbookModel(unitId)?.activeSheetId === activeSheetId
      : !!standalone && standalone.userId() === userId && standalone.workbook().activeSheetId === standaloneActiveSheetId
        && standalone.workbook().sheets.some(candidate => candidate.id === sheetId))
  const current = () => sameTarget() && (studio ? studio.getWorkbookModel(unitId) === model
    && model.sheets.find(item => item.id === sheetId) === sheet && studio.getWorkbookRevision(unitId) === revision
    && studio.editor.history.captureSavepoint(unitId).generation === historyGeneration
    && studio.getWorkbookProtectionPermissionGeneration(unitId) === permissionGeneration
    : standalone?.workbook() === view && JSON.stringify(view) === signature)
  const assertCurrent = () => { if (!current()) throw new Error('保护设置的工作簿、工作表、用户或版本已变化，请重新打开设置。') }
  if (!current()) return undefined
  const request = <T extends object>(data: T) => bindWorkbookCommandGuard({ ...data, unitId, sheetId,
    expectedRevision: revision, expectedHistoryGeneration: historyGeneration, expectedPermissionGeneration: permissionGeneration, expectedUserId: userId }, assertCurrent)
  const getModel = () => studio ? studio.getWorkbookModel(unitId) : publishedModel ?? model
  const permissions = () => studio?.getWorkbookProtectionPermissions(unitId) ?? { createProtect: true, manageProtect: true }
  const executeWindows = (windows: readonly NativeWorkbookWindow[]): boolean => {
    assertCurrent()
    if (studio) return studio.executeCommandSync(WORKBOOK_WINDOW_COMMANDS.set, request({ windows }))
    if (!model.sheets.every(item => canViewWorksheetProtection(item, userId)) || !canEditWorksheetProtection(sheet, userId)) {
      throw new Error('当前用户没有修改工作簿窗口的权限。')
    }
    const candidate = cloneModel(model)
    if (!applyWorkbookWindows(candidate, windows)) return false
    assertNativeWorkbookChanges(model, candidate)
    assertCurrent()
    if (!standalone!.commit(candidate, { current, sameTarget })) return false
    publishedModel = candidate
    return true
  }
  const execute = (commandId: string, data: { rule?: SheetProtectionRule; oldRule?: SheetProtectionRule; ruleId?: string }): boolean => {
    assertCurrent()
    if (studio) return studio.executeCommandSync(commandId, request(data))
    const candidate = cloneModel(model), target = candidate.sheets.find(item => item.id === sheetId)!
    if (commandId === SHEET_SET_PROTECTION_COMMAND) {
      replaceSheetProtection(target, { rule: data.rule!, oldRule: data.oldRule }, userId)
    } else if (commandId === 'sheet.command.set-range-protection') {
      const rule = data.rule as SheetRangeProtectionRule, original = target.rangeProtectionRules?.find(item => item.id === rule.id)
      if (original && original.ownerUserId !== userId || rule.ownerUserId !== userId) throw new Error('只有保护规则创建者可以修改该规则。')
      setSheetRangeProtectionRule(target, rule)
    } else if (commandId === 'sheet.command.remove-range-protection') {
      removeSheetRangeProtectionRule(target, data.ruleId!, userId)
    } else if (commandId === 'sheet.command.add-worksheet-protection') {
      const rule = data.rule as SheetWorksheetProtectionRule
      if (target.worksheetProtection && target.worksheetProtection.ownerUserId !== userId || rule.ownerUserId !== userId) throw new Error('只有工作表保护创建者可以修改该保护。')
      setWorksheetProtectionRule(target, rule)
    } else if (commandId === 'sheet.command.delete-worksheet-protection') {
      if (target.worksheetProtection?.ownerUserId !== undefined && target.worksheetProtection.ownerUserId !== userId) throw new Error('只有工作表保护创建者可以移除该保护。')
      delete target.worksheetProtection
    } else throw new TypeError('未知的保护设置命令。')
    assertWorksheetProtectionChanges(model, candidate, userId); assertRangeProtectionChanges(model, candidate, userId)
    if (equivalentModelData(model, candidate)) return false
    assertCurrent()
    if (!standalone!.commit(candidate, { current, sameTarget })) return false
    publishedModel = candidate
    return true
  }
  const executeNative = async (scope: 'sheet' | 'workbook', protect: boolean, password: string, flags: NativeSheetProtection['flags'], signal: AbortSignal,
    target: NativeWorkbookProtectionTarget = 'structure'): Promise<boolean> => {
    const check = () => {
      signal.throwIfAborted(); assertCurrent()
      if (!permissions()[protect ? 'createProtect' : 'manageProtect']) throw new Error('当前用户没有修改保护设置的权限。')
      if (scope === 'sheet' && !canEditWorksheetProtection(sheet, userId)) throw new Error('当前用户没有工作表编辑权限。')
    }
    check()
    const commands = scope === 'sheet' ? SHEET_NATIVE_PROTECTION_COMMANDS : WORKBOOK_NATIVE_PROTECTION_COMMANDS
    if (studio) return studio.executeCommand(commands[protect ? 'protect' : 'unprotect'], withSheetProtectionPassword(request({ flags, ...(scope === 'workbook' ? { target } : {}) }), password, { signal }))
    const client = new OfficeComputeClient(), candidate = cloneModel(model), context = { unitId, revision: 0, assertCurrent: check }
    try {
      if (scope === 'sheet') {
        const target = candidate.sheets.find(item => item.id === sheetId)!
        const protection = await prepareNativeSheetProtection(client, sheet.nativeProtection, protect, password, flags, context, { signal })
        if (protection) target.nativeProtection = protection; else delete target.nativeProtection
        authorizeNativeProtectionChange(candidate, sheetId, sheet.nativeProtection)
      } else {
        candidate.nativeProtection = await prepareNativeWorkbookProtection(client, model.nativeProtection, protect, password, context, { signal }, target)
        if (target === 'structure' && candidate.metadata) candidate.metadata.structureProtected = protect
        authorizeNativeWorkbookProtection(candidate, model.nativeProtection)
      }
      assertNativeWorkbookChanges(model, candidate)
      assertWorksheetProtectionChanges(model, candidate, userId); assertRangeProtectionChanges(model, candidate, userId)
      check()
      if (equivalentModelData(model, candidate) || !standalone!.commit(candidate, { current, sameTarget })) return false
      publishedModel = candidate; return true
    } finally { client.dispose() }
  }
  const editableRanges = () => effectiveNativeEditableRanges(sheet.nativeEditableRanges)
    .filter(rule => canViewProtectedRanges(sheet, rule.ranges, userId))
  const executeEditableRange = async (input: NativeEditableRangeChange | { kind: 'unlock'; name: string }, password: string, signal?: AbortSignal): Promise<boolean> => {
    const requirePermission = () => {
      signal?.throwIfAborted(); assertCurrent()
      if (studio?.isReadOnly || !canEditWorksheetProtection(sheet, userId)) throw new Error('无权编辑工作表的可编辑区域。')
      if (input.kind !== 'unlock' && !permissions()[input.kind === 'remove' || input.previousName !== undefined ? 'manageProtect' : 'createProtect']) {
        throw new Error('无权设置工作表的可编辑区域。')
      }
    }
    requirePermission()
    if (studio) return input.kind === 'unlock'
      ? studio.executeCommand(NATIVE_EDITABLE_RANGE_COMMANDS.unlock, withSheetProtectionPassword(request({ name: input.name }), password, { signal }))
      : studio.executeCommand(NATIVE_EDITABLE_RANGE_COMMANDS.change, withSheetProtectionPassword(request({ change: input }), password, { signal }))
    const client = new OfficeComputeClient(), context = { unitId, revision: 0, assertCurrent: requirePermission }
    try {
      if (input.kind === 'unlock') {
        if (!standalone!.nativeEditableRangeSessions) throw new Error('当前工作台没有可编辑区域会话。')
        const range = await verifyNativeEditableRange(client, sheet, input.name, password, context, { signal })
        if (!canViewProtectedRanges(sheet, range.ranges, userId)) throw new Error('当前用户无权查看此区域。')
        standalone!.nativeEditableRangeSessions.grant(unitId, userId, sheet, range)
        return true
      }
      const rules = await prepareNativeEditableRangeChange(client, sheet, input, password, context, { signal })
      const previousName = input.kind === 'remove' ? input.name : input.previousName
      const matches = (name: string, target?: string) => target !== undefined && nativeEditableRangeName(name) === nativeEditableRangeName(target)
      const affected = [...(sheet.nativeEditableRanges ?? []).filter(rule => matches(rule.name, previousName)),
        ...rules.filter(rule => input.kind === 'save' && matches(rule.name, input.name.trim()))].flatMap(rule => rule.ranges)
      if (!canViewProtectedRanges(sheet, affected, userId) || !canEditProtectedRanges(sheet, affected, userId)) throw new Error('当前用户无权访问这些单元格范围。')
      const candidate = cloneModel(model)
      candidate.sheets.find(item => item.id === sheetId)!.nativeEditableRanges = rules
      authorizeNativeEditableRangeChange(candidate, sheet)
      assertNativeWorkbookChanges(model, candidate)
      requirePermission()
      if (equivalentModelData(model, candidate) || !standalone!.commit(candidate, { current, sameTarget })) return false
      publishedModel = candidate; return true
    } finally { client.dispose() }
  }
  return { studio, unitId, sheetId, model, sheet, view, userId, revision, historyGeneration, permissionGeneration, directory,
    sameTarget, current, assertCurrent, request, execute, executeNative, executeWindows, editableRanges, executeEditableRange, getModel, permissions,
    revoke: () => { revoked = true } }
}

export type SheetProtectionUiHost = NonNullable<ReturnType<typeof captureSheetProtectionUiHost>>
