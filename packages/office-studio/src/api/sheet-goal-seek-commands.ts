import type { OfficeStudio } from './office-studio.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import type { Disposable } from './events.ts'
import type { GoalSeekOptions } from '../compute/goal-seek-protocol.ts'
import { validateGoalSeekOptions } from '../compute/goal-seek-protocol.ts'
import { cloneModel } from '../domain/serialization.ts'
import { applyCellValue } from './model-utils.ts'
import { sheetDataQuery } from './sheet-data-query.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { goalSeekCells, goalSeekCellRange } from '../features/sheet-workbench/sheet-goal-seek-model.ts'
import { runSheetGoalSeek, acceptSheetGoalSeek, type SheetGoalSeekRuntime, type SheetGoalSeekResult } from '../features/sheet-workbench/sheet-goal-seek-service.ts'
import { createWorkbookFormulaClock, setWorkbookFormulaClock } from '../features/formula/workbook-formula-clock.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { OPEN_SHEET_GOAL_SEEK_OPERATION, openSheetGoalSeekEditor, disposeSheetGoalSeekEditors } from './sheet-goal-seek-editors.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import type { SheetRangeCommandInput } from '../features/sheet-workbench/sheet-range-command.ts'

export const SHEET_GOAL_SEEK_COMMAND = 'sheet.command.goal-seek'
export interface SheetGoalSeekCommandInput extends Omit<GoalSeekOptions, 'tolerance' | 'maxIterations'> {
  unitId: string; tolerance?: number; maxIterations?: number; expectedRevision?: number
}
const runtimes = new WeakMap<object, SheetGoalSeekRuntime>()
export function bindSheetGoalSeekRuntime<T extends object>(input: T, runtime: SheetGoalSeekRuntime): T { runtimes.set(input, runtime); return input }
function plain(value: unknown, fields: readonly string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length) throw new TypeError('单变量求解参数必须是普通对象。')
  const result: Record<string, unknown> = {}
  for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(value))) {
    if (!fields.includes(key) || !descriptor.enumerable || !('value' in descriptor)) throw new TypeError('单变量求解参数含无效字段或访问器。')
    result[key] = descriptor.value
  }
  return result
}
export function sheetGoalSeekCommandInput(raw: unknown): SheetGoalSeekCommandInput & GoalSeekOptions {
  const value = plain(raw, ['unitId', 'formulaCell', 'changingCell', 'targetValue', 'tolerance', 'maxIterations', 'expectedRevision'])
  if (typeof value.unitId !== 'string' || !value.unitId.trim() || value.expectedRevision !== undefined
    && (!Number.isSafeInteger(value.expectedRevision) || Number(value.expectedRevision) < 0)) throw new TypeError('单变量求解文档或版本无效。')
  const options = { formulaCell: plain(value.formulaCell, ['sheetId', 'row', 'column']), changingCell: plain(value.changingCell, ['sheetId', 'row', 'column']),
    targetValue: value.targetValue, tolerance: value.tolerance === undefined ? 0.0001 : value.tolerance,
    maxIterations: value.maxIterations === undefined ? 100 : value.maxIterations }
  validateGoalSeekOptions(options)
  return { ...options, unitId: value.unitId, expectedRevision: value.expectedRevision as number | undefined }
}
export function registerSheetGoalSeekCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const command = api.registerCommand<unknown, SheetGoalSeekResult>(SHEET_GOAL_SEEK_COMMAND, async raw => {
    const input = sheetGoalSeekCommandInput(raw), { unitId, expectedRevision, ...options } = input
    const runtime = runtimes.get(raw as object) ?? {}, guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const workbook = api.getWorkbookModel(unitId)
    if (!workbook) throw new Error('求解工作簿不存在。')
    const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId,
      locale = api.regionalSettings.region.value, history = api.editor.history.units[unitId], custom = api.getFormulaCustomFunctions()
    const formulaQuery = sheetDataQuery(api, unitId, options.formulaCell.sheetId), changingQuery = sheetDataQuery(api, unitId, options.changingCell.sheetId)
    if (expectedRevision !== undefined && expectedRevision !== revision) throw new Error('工作簿已更改，请重新求解。')
    const assertCurrent = () => {
      runtime.signal?.throwIfAborted(); guard?.(); formulaQuery.access.assertCurrent?.(); changingQuery.access.assertCurrent?.(); custom.assertCurrent()
      if (api.regionalSettings.region.value !== locale || workbookCommandParamsSignature(raw) !== signature) throw new Error('求解参数或数字地区已更改。')
      api.assertCanViewRange(unitId, options.formulaCell.sheetId, goalSeekCellRange(options.formulaCell))
      api.assertCanViewRange(unitId, options.changingCell.sheetId, goalSeekCellRange(options.changingCell))
      api.assertCanEditWorksheet(unitId, options.changingCell.sheetId); api.assertCanEditRange(unitId, options.changingCell.sheetId, goalSeekCellRange(options.changingCell))
      formulaQuery.access.assertCurrent?.(); changingQuery.access.assertCurrent?.(); guard?.()
    }
    assertCurrent()
    const cells = goalSeekCells(workbook, options)
    const clock = createWorkbookFormulaClock(), output = await runSheetGoalSeek(workbook, options, runtime,
      { client, unitId, revision, userId, locale, clock, custom, assertCurrent })
    assertCurrent()
    const accepted = await acceptSheetGoalSeek(cloneModel(output), runtime) && output.state.changingValue !== null
    assertCurrent()
    if (!accepted) return { ...output, accepted: false, changed: false }
    const candidate = cloneModel(workbook), changedSheet = candidate.sheets.find(sheet => sheet.id === cells.changingSheet.id)!
    changedSheet.cells[cells.changingKey] = applyCellValue(changedSheet.cells[cells.changingKey], options.changingCell.row, options.changingCell.column,
      output.state.changingValue, candidate, changedSheet)
    setWorkbookFormulaClock(candidate, clock)
    assertSheetRangeChangedValuesValid(cells.changingSheet, candidate, changedSheet.id, { userId, region: locale })
    const prepared = await api.prepareWorkbookCandidate(candidate, { recalculate: true, previous: workbook, expectedRevision: revision,
      signal: runtime.signal, timeoutMs: runtime.timeoutMs, assertCurrent })
    prepared.assertCurrent(); assertCurrent()
    const changing = prepared.workbook.sheets.find(sheet => sheet.id === cells.changingSheet.id)?.cells[cells.changingKey]
    if (changing?.value !== output.state.changingValue || changing.formula) throw new Error('依赖重算改变了求解输入，已取消提交。')
    assertSheetRangeChangedValuesValid(cells.changingSheet, prepared.workbook, cells.changingSheet.id, { userId, region: locale })
    const finalValue = prepared.workbook.sheets.find(sheet => sheet.id === cells.formulaSheet.id)?.cells[cells.formulaKey]?.value
    if (typeof finalValue !== 'number' || !Number.isFinite(finalValue) || output.state.currentValue === null
      || Math.abs(finalValue - output.state.currentValue) >= options.tolerance) throw new Error('完整依赖重算与求解试算不一致，请检查易变或自定义公式后重新求解。')
    const changed = api.commitWorkbookCandidate(unitId, '单变量求解', prepared.workbook,
      { preserveStyleInheritance: true, recalculate: false, assertCurrent: () => { prepared.assertCurrent(); assertCurrent() } })
    const published = api.getWorkbookModel(unitId), publishedRevision = api.getWorkbookRevision(unitId)
    if (changed) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: unitId, sheetId: cells.changingSheet.id,
      ranges: [{ unitId, sheetId: cells.changingSheet.id, startRow: options.changingCell.row, endRow: options.changingCell.row,
        startColumn: options.changingCell.column, endColumn: options.changingCell.column }] }),
      () => api.currentUserId === userId && api.getWorkbookModel(unitId) === published && api.getWorkbookRevision(unitId) === publishedRevision
        && publishedRevision === revision + 1 && api.editor.history.units[unitId] === history)
    return { ...output, accepted: true, changed }
  }, { asynchronous: true })
  const open = api.registerCommand<SheetRangeCommandInput, boolean>(OPEN_SHEET_GOAL_SEEK_OPERATION, input => {
    const target = resolveSheetRangeCommandTarget(api, input), range = target.ranges[0]
    if (target.ranges.length !== 1 || !range || range.startRow !== range.endRow || range.startCol !== range.endCol) throw new Error('请选择一个单元格。')
    api.assertCanViewRange(target.unitId, target.sheetId, range)
    return openSheetGoalSeekEditor(api, target.unitId, { unitId: target.unitId, sheetId: target.sheetId, range })
  })
  return { dispose: () => { command.dispose(); open.dispose(); disposeSheetGoalSeekEditors(api) } }
}
