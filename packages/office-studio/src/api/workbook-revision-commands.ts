import type { OfficeStudio } from './office-studio.ts'
import { applyCellValue } from './model-utils.ts'
import {
  appendWorkbookRevisionDecision, workbookRevisionTarget, workbookReviewRows,
  type WorkbookRevisionAction, type WorkbookRevisionRow, type WorkbookReviewAccess,
} from '../features/sheet-protection/workbook-revision-review.ts'
import type { WorkbookModel } from '../domain/model.ts'
import { assertFormulaSpillContentEdit } from '../features/sheet-workbench/sheet-formula-spill-protection.ts'
import { validateSheetDataValidationChanges } from '../features/sheet-validation/validation-engine.ts'
import { sheetValidationSourceReader } from '../features/sheet-validation/validation-value-read.ts'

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
    const target = workbookRevisionTarget(entry)
    const sheet = candidate.sheets.find(sheet => sheet.id === entry.sheetId)
    const source = current.sheets.find(sheet => sheet.id === entry.sheetId)
    if (!entry.canReject || !target || !sheet || !source || !entry.before) throw new Error('单元格已变化，无法恢复修订前的内容。')
    assertFormulaSpillContentEdit(sheet, [target.range])
    const key = `${target.row}:${target.col}`
    sheet.cells[key] = applyCellValue(sheet.cells[key], target.row, target.col,
      { v: entry.before.value, f: entry.before.formula ?? null, t: entry.before.dataType }, candidate, sheet)
    const validation = validateSheetDataValidationChanges(candidate, sheet.id,
      [{ row: target.row, column: target.col }], sheetValidationSourceReader(userId), region)
    if (validation.blocked) throw new Error(validation.issues[0]?.message ?? '修订前的值未通过数据验证。')
  } else if (!entry.canAccept) {
    throw new Error('当前用户无法接受此修订。')
  }
  appendWorkbookRevisionDecision(candidate, entry, action, userId)
}

export function registerWorkbookRevisionCommands(api: OfficeStudio) {
  const readable = (action: () => void) => { try { action(); return true } catch { return false } }
  function access(unitId: string, workbook: WorkbookModel): WorkbookReviewAccess {
    return {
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
  }
  function list(unitId: string): WorkbookRevisionRow[] {
    const workbook = api.getWorkbookModel(unitId)
    if (workbook) api.assertContentReadAllowed(unitId)
    return workbook ? workbookReviewRows(workbook, access(unitId, workbook)) : []
  }
  const registrations = [
    api.registerCommand<{ unitId: string }, WorkbookRevisionRow[]>(WORKBOOK_REVISION_COMMANDS.list, input => list(input.unitId)),
    api.registerCommand<{ unitId: string }, boolean>(WORKBOOK_REVISION_COMMANDS.open, input => list(input.unitId).length > 0),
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
      return api.commitWorkbook(input.unitId, input.action === 'accept' ? '接受修订' : '拒绝修订', candidate =>
        applyWorkbookRevision(candidate, workbook, entry, input.action, actor, api.regionalSettings.region.value),
      { expectedRevision: revision, expectedHistoryGeneration: generation, assertCurrent, recalculate: input.action === 'reject' })
    }),
  ]
  return { dispose() { for (const registration of registrations) registration.dispose() } }
}
