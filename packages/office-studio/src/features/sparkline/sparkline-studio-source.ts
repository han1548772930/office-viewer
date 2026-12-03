import type { OfficeStudio } from '../../api/office-studio.ts'
import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import type { SparklineSourceExternalWorkbook, SparklineSourceWorkbook } from './sparkline-source.ts'
import { ComputeError } from '../../compute/errors.ts'

/** Detached scopes borrow all currently loaded author models and one function snapshot. */
export function createSparklineStudioSourceScope(studio: OfficeStudio, root: WorkbookModel, options: { deferSources?: boolean; assertCurrent?: () => void } = {}): SparklineSourceWorkbook<SpreadsheetSheet> {
  const userId = studio.currentUserId, customFunctions = studio.getFormulaCustomFunctions(), contexts: SparklineSourceExternalWorkbook<SpreadsheetSheet>[] = []
  const owners = studio.getWorkbookIds().map(unitId => {
    const model = studio.getWorkbookModel(unitId)!, history = studio.editor.history.captureSavepoint(unitId)
    return { unitId, model, revision: studio.getWorkbookRevision(unitId), generation: history.generation,
      historyRevision: history.revision, protection: studio.getWorkbookProtectionPermissionGeneration(unitId) }
  })
  const assertCurrent = () => {
    options.assertCurrent?.(); customFunctions.assertCurrent()
    const ids = studio.getWorkbookIds()
    if (studio.isDisposed || studio.currentUserId !== userId || ids.length !== owners.length || ids.some(id => !owners.some(owner => owner.unitId === id))) {
      throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图已加载来源或用户已改变。')
    }
    for (const owner of owners) {
      const history = studio.editor.history.captureSavepoint(owner.unitId)
      if (studio.getWorkbookModel(owner.unitId) !== owner.model || studio.getWorkbookRevision(owner.unitId) !== owner.revision
        || history.generation !== owner.generation || history.revision !== owner.historyRevision
        || studio.getWorkbookProtectionPermissionGeneration(owner.unitId) !== owner.protection) throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图来源内容、历史或权限已改变。')
    }
  }
  for (const owner of owners) {
    const model = owner.unitId === root.id ? root : owner.model
    const aliases = [model.name, model.metadata?.fileName, model.metadata?.originalFileName, model.metadata?.sourceFileName]
      .filter((value): value is string => typeof value === 'string' && Boolean(value.trim()))
      .flatMap(value => /\.(?:xlsx|xlsm|xlsb|xls)$/iu.test(value) ? [value] : [value, `${value}.xlsx`])
    const canReadSource = (sheet: SpreadsheetSheet, range: CellRange) => {
      assertCurrent()
      try { studio.assertContentReadAllowed(owner.unitId) } catch { return false }
      return canViewWorksheetProtection(sheet, userId) && canViewProtectedRanges(sheet,
        [range, ...sheet.mergedRanges.filter(merge => merge.startRow <= range.endRow && merge.endRow >= range.startRow
          && merge.startCol <= range.endCol && merge.endCol >= range.startCol)], userId)
    }
    contexts.push({ unitId: owner.unitId, aliases: [...new Set(aliases)], sheets: model.sheets, metadata: model.metadata, tables: model.tables,
      formulaWorkbook: model, customFunctions, userId, canReadSource, assertCurrent,
      ...(options.deferSources ? { expressionResolver: () => undefined } : {}) })
  }
  for (const scope of contexts) scope.externalWorkbooks = contexts
  const scope = contexts.find(value => value.unitId === root.id)
  if (!scope) throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图所属工作簿已关闭。')
  return scope
}
