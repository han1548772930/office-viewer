import { SheetCopyTypes } from '../domain/sheet-clipboard-modes.ts'
import { SheetAxes, SheetAxisEditKinds } from '../domain/sheet-axis-structure.ts'
import type { OfficeStudio } from './office-studio.ts'
import { applyCellValue } from './model-utils.ts'
import {
  appendWorkbookRevisionDecision, restoredWorkbookRevisionStyle, workbookRevisionAxisEdit, workbookRevisionTarget, workbookReviewRows,
  type WorkbookRevisionAction, type WorkbookRevisionRow, type WorkbookReviewAccess,
} from '../features/sheet-protection/workbook-revision-review.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { nativeSheetRestriction } from '../domain/sheet-native-protection.ts'
import { assertFormulaSpillContentEdit } from '../features/sheet-workbench/sheet-formula-spill-protection.ts'
import { validateSheetDataValidationChanges } from '../features/sheet-validation/validation-engine.ts'
import { sheetValidationSourceReader } from '../features/sheet-validation/validation-value-read.ts'
import { planWorksheetRename } from '../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { planWorkbookAxisStructureCommand, sheetAxisStructureAffectedRange } from '../features/sheet-workbench/sheet-axis-structure-command.ts'
import { authorizeNativeAxisPlan, nativeCellLocked } from '../features/sheet-protection/sheet-native-capabilities.ts'
import { assertSheetRangesEditable, sheetRangesEqual } from '../features/sheet-workbench/sheet-range-command.ts'
import { applySheetClipboardPastePlan, captureSheetClipboard, createSheetClipboardPastePlan } from '../features/sheet-workbench/sheet-clipboard.ts'
import { workbookRevisionMoveCanReturn } from '../features/sheet-protection/workbook-revision-move.ts'

export const WORKBOOK_REVISION_COMMANDS = {
  open: 'sheet.operation.open-workbook-revisions',
  list: 'sheet.operation.list-workbook-revisions',
  decide: 'sheet.command.review-workbook-revision',
} as const

export interface WorkbookRevisionInput {
  unitId: string
  logId: string
  revisionId: number
  action: WorkbookRevisionAction
  expectedRevision?: number
}

export function applyWorkbookRevision(candidate: WorkbookModel, current: WorkbookModel, entry: WorkbookRevisionRow,
  action: WorkbookRevisionAction, userId: string, region: string): void {
  if (action === 'reject') {
    if (!entry.canReject) throw new Error('当前状态无法恢复修订前的内容。')
    if (entry.sheetRename && entry.sheetId) {
      const plan = planWorksheetRename(current, entry.sheetId, entry.sheetRename.previousName, userId)
      if (!plan.changed) throw new Error('工作表名称已变化，无法恢复更名前的名称。')
      Object.assign(candidate, plan.workbook)
      appendWorkbookRevisionDecision(candidate, entry, action, userId)
      return
    }
    if (entry.moveTargets && current.id) {
      const move = entry.moveTargets
      const source = current.sheets.find(sheet => sheet.id === move.sourceSheetId)
      if (!source || !workbookRevisionMoveCanReturn(source, move)) throw new Error('原区域已有其他内容，无法恢复移动前的位置。')
      const from = { unitId: current.id, sheetId: move.destinationSheetId, range: move.destination }
      const to = { unitId: current.id, sheetId: move.sourceSheetId, range: move.source }
      const snapshot = captureSheetClipboard(current, from, { copyType: SheetCopyTypes.Cut, userId })
      if (!snapshot.source || !sheetRangesEqual(snapshot.source.range, from.range)) throw new Error('修订区域仅覆盖部分合并单元格。')
      const plan = createSheetClipboardPastePlan(current, to, snapshot, 'all', { userId, region })
      if (!plan.result.accepted || plan.result.ranges.length !== 1 || !sheetRangesEqual(plan.result.ranges[0]!, to.range)) {
        throw new Error(plan.result.issues[0]?.message ?? '无法恢复移动前的单元格区域。')
      }
      applySheetClipboardPastePlan(candidate, plan)
      appendWorkbookRevisionDecision(candidate, entry, action, userId)
      return
    }
    const axis = workbookRevisionAxisEdit(entry)
    if (axis && entry.sheetId) {
      const plan = planWorkbookAxisStructureCommand(current, entry.sheetId, [axis], userId)
      const sheet = plan.workbook.sheets.find(value => value.id === entry.sheetId)
      if (!sheet) throw new Error('找不到修订所属工作表。')
      const cells = entry.rowColumn?.removedCells ?? []
      if (axis.kind === SheetAxisEditKinds.Insert && cells.length) {
        const restored = new Set<string>()
        for (const { row, column, cell, styleId } of cells) {
          const index = axis.axis === SheetAxes.Row ? row : column
          if (!Number.isSafeInteger(row) || !Number.isSafeInteger(column) || row < 0 || row >= (sheet.rowCount ?? 1_048_576)
            || column < 0 || column >= (sheet.columnCount ?? 16_384) || index < axis.start || index >= axis.start + axis.count
            || sheet.nativeProtection?.flags.sheet && (cell.formula || nativeCellLocked(plan.workbook, sheet, row, column))) {
            throw new Error('修订中包含无法恢复的单元格。')
          }
          const range = { startRow: row, endRow: row, startCol: column, endCol: column }
          assertSheetRangesEditable(sheet, [range], userId)
          assertFormulaSpillContentEdit(sheet, [range])
          const style = styleId === undefined ? undefined : restoredWorkbookRevisionStyle(current, styleId)
          if (styleId !== undefined && (!style || nativeSheetRestriction(sheet.nativeProtection, 'formatCells'))) {
            throw new Error('无法恢复修订前的单元格格式。')
          }
          const key = `${row}:${column}`
          if (restored.has(key)) throw new Error('修订中存在重复坐标，无法恢复单元格。')
          restored.add(key)
          sheet.cells[key] = applyCellValue(sheet.cells[key], row, column,
            { v: cell.value, f: cell.formula ?? null, t: cell.dataType, ...(style ? { s: style } : {}) }, plan.workbook, sheet)
        }
        const validation = validateSheetDataValidationChanges(plan.workbook, sheet.id, cells, sheetValidationSourceReader(userId), region)
        if (validation.blocked) throw new Error(validation.issues[0]?.message ?? '修订前的值未通过数据验证。')
      }
      Object.assign(candidate, plan.workbook)
      appendWorkbookRevisionDecision(candidate, entry, action, userId)
      authorizeNativeAxisPlan(current, candidate)
      return
    }
    const target = workbookRevisionTarget(entry)
    const sheet = candidate.sheets.find(sheet => sheet.id === entry.sheetId)
    const source = current.sheets.find(sheet => sheet.id === entry.sheetId)
    if (!target || !sheet || !source || !entry.before) throw new Error('单元格已变化，无法恢复修订前的内容。')
    assertFormulaSpillContentEdit(sheet, [target.range])
    const style = entry.cellStyles && restoredWorkbookRevisionStyle(current, entry.cellStyles.before)
    if (entry.cellStyles && (!style || nativeSheetRestriction(sheet.nativeProtection, 'formatCells'))) {
      throw new Error('无法恢复修订前的单元格格式。')
    }
    const key = `${target.row}:${target.col}`
    sheet.cells[key] = applyCellValue(sheet.cells[key], target.row, target.col,
      { v: entry.before.value, f: entry.before.formula ?? null, t: entry.before.dataType, ...(style ? { s: style } : {}) }, candidate, sheet)
    const validation = validateSheetDataValidationChanges(candidate, sheet.id,
      [{ row: target.row, column: target.col }], sheetValidationSourceReader(userId), region)
    if (validation.blocked) throw new Error(validation.issues[0]?.message ?? '修订前的值未通过数据验证。')
  } else if (!entry.canAccept) {
    throw new Error('当前用户无法接受此修订。')
  }
  appendWorkbookRevisionDecision(candidate, entry, action, userId)
}

export function listWorkbookRevisionRows(api: OfficeStudio, unitId: string): WorkbookRevisionRow[] {
  const workbook = api.getWorkbookModel(unitId)
  if (!workbook) return []
  api.assertContentReadAllowed(unitId)
  const readable = (action: () => void) => { try { action(); return true } catch { return false } }
  const access: WorkbookReviewAccess = {
      canView: (sheet, range) => readable(() => {
        api.assertCanViewWorksheet(unitId, sheet.id)
        api.assertCanViewRange(unitId, sheet.id, range ?? { startRow: 0, startCol: 0,
          endRow: Math.max(0, (sheet.rowCount ?? 1_048_576) - 1), endCol: Math.max(0, (sheet.columnCount ?? 16_384) - 1) })
      }),
      canEdit: (sheet, range) => readable(() => {
        api.assertCanEditWorksheet(unitId, sheet.id)
        if (range) api.assertCanEditRange(unitId, sheet.id, range)
        if (workbook.nativeProtection?.flags.revisions) throw new Error('工作簿修订受保护。')
      }),
  }
  return workbookReviewRows(workbook, access)
}

export function registerWorkbookRevisionCommands(api: OfficeStudio) {
  const list = (unitId: string): WorkbookRevisionRow[] => listWorkbookRevisionRows(api, unitId)
  const registrations = [
    api.registerCommand<{ unitId: string }, WorkbookRevisionRow[]>(WORKBOOK_REVISION_COMMANDS.list, input => input?.unitId ? list(input.unitId) : []),
    api.registerCommand<{ unitId: string }, boolean>(WORKBOOK_REVISION_COMMANDS.open, input => !!input?.unitId && list(input.unitId).length > 0),
    api.registerCommand<WorkbookRevisionInput, boolean>(WORKBOOK_REVISION_COMMANDS.decide, input => {
      if (!input || !['accept', 'reject'].includes(input.action) || typeof input.logId !== 'string'
        || !Number.isSafeInteger(input.revisionId)) throw new TypeError('修订裁决参数无效。')
      const workbook = api.getWorkbookModel(input.unitId)
      const revision = api.getWorkbookRevision(input.unitId), actor = api.currentUserId
      const generation = api.editor.history.captureSavepoint(input.unitId).generation
      const entry = list(input.unitId).find(row => row.logId === input.logId && row.revisionId === input.revisionId)
      if (!workbook || !entry) throw new Error('找不到有权审阅的修订。')
      const assertCurrent = () => {
        if (api.getWorkbookModel(input.unitId) !== workbook || api.currentUserId !== actor
          || api.getWorkbookRevision(input.unitId) !== revision || input.expectedRevision !== undefined && input.expectedRevision !== revision
          || api.editor.history.captureSavepoint(input.unitId).generation !== generation) throw new Error('审阅期间工作簿或权限已变化。')
        const current = list(input.unitId).find(row => row.logId === entry.logId && row.revisionId === entry.revisionId)
        if (!(input.action === 'reject' ? current?.canReject : current?.canAccept)) throw new Error('当前用户无法裁决此修订。')
      }
      assertCurrent()
      const rename = input.action === 'reject' && entry.sheetRename && entry.sheetId ? {
        workbookId: input.unitId, sheetId: entry.sheetId, oldName: entry.sheetRename.currentName, newName: entry.sheetRename.previousName,
      } : undefined
      const axis = input.action === 'reject' ? workbookRevisionAxisEdit(entry) : undefined
      const sheet = axis && workbook.sheets.find(sheet => sheet.id === entry.sheetId)
      if (rename) {
        const event = { ...rename, cancel: false }
        api.events.emit('BeforeSheetNameChange', event)
        if (event.cancel) return false
        assertCurrent()
      }
      const changed = api.commitWorkbook(input.unitId, input.action === 'accept' ? '接受修订' : '拒绝修订', candidate =>
        applyWorkbookRevision(candidate, workbook, entry, input.action, actor, api.regionalSettings.region.value),
      { expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent, recalculate: input.action === 'reject', preserveStyleInheritance: !!axis || !!entry.cellStyles })
      if (changed && rename) api.events.emit('SheetNameChanged', rename)
      if (changed && axis && sheet) {
        const range = sheetAxisStructureAffectedRange(sheet, axis)
        api.publishObserverEvent('SheetStructureChanged', () => ({ workbookId: input.unitId, sheetId: sheet.id, edits: [axis] }))
        api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: input.unitId, sheetId: sheet.id, ranges: [{ unitId: input.unitId,
          sheetId: sheet.id, startRow: range.startRow, endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol }] }))
      }
      return changed
    }),
  ]
  return { dispose() { for (const registration of registrations) registration.dispose() } }
}
