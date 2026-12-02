import type { OfficeStudio } from '../../api/office-studio.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { createBlankWorkbook, type SheetRangeProtectionRule, type SheetWorksheetProtectionRule, type WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { applyExcelWorkbookView, type ExcelWorkbookView } from '../../services/excelViewAdapter.ts'
import { assertRangeProtectionChanges, assertWorksheetProtectionChanges, removeSheetRangeProtectionRule,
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
  const signature = view ? JSON.stringify(view) : undefined
  let publishedModel: WorkbookModel | undefined
  let revoked = false
  const sameTarget = () => !revoked && context.active() && context.studio() === studio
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
    expectedRevision: revision, expectedHistoryGeneration: historyGeneration, expectedUserId: userId }, assertCurrent)
  const getModel = () => studio ? studio.getWorkbookModel(unitId) : publishedModel ?? model
  const permissions = () => studio?.getWorkbookProtectionPermissions(unitId) ?? { createProtect: true, manageProtect: true }
  const execute = (commandId: string, data: { rule?: SheetRangeProtectionRule | SheetWorksheetProtectionRule; ruleId?: string }): boolean => {
    assertCurrent()
    if (studio) return studio.executeCommandSync(commandId, request(data))
    const candidate = cloneModel(model), target = candidate.sheets.find(item => item.id === sheetId)!
    if (commandId === 'sheet.command.set-range-protection') {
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
  return { studio, unitId, sheetId, model, sheet, view, userId, revision, historyGeneration, permissionGeneration,
    sameTarget, current, assertCurrent, request, execute, getModel, permissions,
    revoke: () => { revoked = true } }
}

export type SheetProtectionUiHost = NonNullable<ReturnType<typeof captureSheetProtectionUiHost>>
