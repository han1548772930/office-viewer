import type { OfficeStudio } from './office-studio.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import type { Disposable } from './events.ts'
import { validateSolverOptions, type SolverOptions } from '../compute/solver-protocol.ts'
import { cloneModel } from '../domain/serialization.ts'
import { applyCellValue } from './model-utils.ts'
import { sheetDataQuery } from './sheet-data-query.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { solverCells, solverReadAddresses, solverCellRange } from '../features/sheet-workbench/sheet-solver-model.ts'
import { runSheetSolver, acceptSheetSolver, type SheetSolverRuntime, type SheetSolverResult } from '../features/sheet-workbench/sheet-solver-service.ts'
import { createWorkbookFormulaClock, setWorkbookFormulaClock } from '../features/formula/workbook-formula-clock.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { OPEN_SHEET_SOLVER_OPERATION, openSheetSolverEditor, disposeSheetSolverEditors } from './sheet-solver-editors.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import type { SheetRangeCommandInput } from '../features/sheet-workbench/sheet-range-command.ts'
import { writeSheetSolverSettings, clearSheetSolverSettings } from '../features/sheet-workbench/sheet-solver-persistence.ts'

export const SHEET_SOLVER_COMMAND = 'sheet.command.solve'
export const SHEET_SOLVER_SETTINGS_COMMAND = 'sheet.command.set-solver-settings'
export const SHEET_SOLVER_RESET_COMMAND = 'sheet.command.reset-solver-settings'
export interface SheetSolverCommandInput extends SolverOptions { unitId: string; expectedRevision?: number }
const runtimes = new WeakMap<object, SheetSolverRuntime>()
export function bindSheetSolverRuntime<T extends object>(input: T, runtime: SheetSolverRuntime): T { runtimes.set(input, runtime); return input }
function plain(value: unknown, depth = 0): unknown {
  if (value === undefined || value === null || ['string', 'number', 'boolean'].includes(typeof value)) return value
  if (typeof value !== 'object' || depth > 5 || Object.getOwnPropertySymbols(value).length
    || ![Object.prototype, Array.prototype, null].includes(Object.getPrototypeOf(value))) throw new TypeError('规划求解参数必须是普通数据。')
  const descriptors = Object.getOwnPropertyDescriptors(value), keys = Object.keys(descriptors)
  if (keys.length > 10_001) throw new TypeError('规划求解参数超出范围。')
  const result: Record<string, unknown> = Object.create(null)
  for (const key of keys) {
    if (Array.isArray(value) && key === 'length') continue
    const entry = descriptors[key]!
    if (!('value' in entry) || !entry.enumerable) throw new TypeError('规划求解参数不能包含访问器。')
    result[key] = plain(entry.value, depth + 1)
  }
  if (!Array.isArray(value)) return result
  if (Object.keys(result).length !== value.length || Object.keys(result).some((key, index) => key !== String(index))) throw new TypeError('规划求解数组必须连续。')
  return Object.values(result)
}
export function sheetSolverCommandInput(raw: unknown): SheetSolverCommandInput {
  const copy = plain(raw)
  if (!copy || typeof copy !== 'object' || Array.isArray(copy)) throw new TypeError('规划求解参数无效。')
  const { unitId, expectedRevision, ...options } = copy as Record<string, unknown>
  if (typeof unitId !== 'string' || !unitId.trim() || expectedRevision !== undefined && (!Number.isSafeInteger(expectedRevision) || Number(expectedRevision) < 0)) throw new TypeError('规划求解文档或版本无效。')
  validateSolverOptions(options)
  return { ...options, unitId, expectedRevision: expectedRevision as number | undefined }
}
export function registerSheetSolverCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const resetSettings = api.registerCommand<SheetRangeCommandInput, boolean>(SHEET_SOLVER_RESET_COMMAND, raw => {
    const target = resolveSheetRangeCommandTarget(api, raw), guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw)
    const query = sheetDataQuery(api, target.unitId, target.sheetId), workbook = api.getWorkbookModel(target.unitId)!
    const current = () => {
      guard?.(); query.access.assertCurrent?.()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('重置规划求解的目标已更改。')
      api.assertCanEditWorksheet(target.unitId, target.sheetId); query.access.assertCurrent?.(); guard?.()
    }
    current(); const candidate = cloneModel(workbook); clearSheetSolverSettings(candidate, target.sheetId); current()
    return api.commitWorkbookCandidate(target.unitId, '重置规划求解参数', candidate, { recalculate: false, preserveStyleInheritance: true, assertCurrent: current })
  })
  const saveSettings = api.registerCommand<unknown, boolean>(SHEET_SOLVER_SETTINGS_COMMAND, raw => {
    const { unitId, expectedRevision, ...options } = sheetSolverCommandInput(raw), guard = workbookCommandGuard(raw)
    guard?.()
    const workbook = api.getWorkbookModel(unitId)
    if (!workbook) throw new Error('规划求解工作簿不存在。')
    const signature = workbookCommandParamsSignature(raw), query = sheetDataQuery(api, unitId, options.objective.sheetId)
    if (expectedRevision !== undefined && expectedRevision !== api.getWorkbookRevision(unitId)) throw new Error('工作簿已更改，请重新设置参数。')
    const current = () => {
      guard?.(); query.access.assertCurrent?.()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('规划求解参数已更改。')
      api.assertCanEditWorksheet(unitId, options.objective.sheetId)
      for (const address of solverReadAddresses(options)) api.assertCanViewRange(unitId, address.sheetId, solverCellRange(address))
      query.access.assertCurrent?.(); guard?.()
    }
    current()
    const candidate = cloneModel(workbook); writeSheetSolverSettings(candidate, options); current()
    return api.commitWorkbookCandidate(unitId, '规划求解参数', candidate, { recalculate: false, preserveStyleInheritance: true, assertCurrent: current })
  })
  const command = api.registerCommand<unknown, SheetSolverResult>(SHEET_SOLVER_COMMAND, async raw => {
    const { unitId, expectedRevision, ...options } = sheetSolverCommandInput(raw)
    const runtime = runtimes.get(raw as object) ?? {}, guard = workbookCommandGuard(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const workbook = api.getWorkbookModel(unitId)
    if (!workbook) throw new Error('规划求解工作簿不存在。')
    const revision = api.getWorkbookRevision(unitId), userId = api.currentUserId, locale = api.regionalSettings.region.value,
      history = api.editor.history.units[unitId], custom = api.getFormulaCustomFunctions()
    if (expectedRevision !== undefined && expectedRevision !== revision) throw new Error('工作簿已更改，请重新求解。')
    const addresses = solverReadAddresses(options), queries = [...new Set(addresses.map(cell => cell.sheetId))].map(sheetId => sheetDataQuery(api, unitId, sheetId))
    const assertCurrent = () => {
      runtime.signal?.throwIfAborted(); guard?.(); custom.assertCurrent()
      for (const query of queries) query.access.assertCurrent?.()
      if (api.regionalSettings.region.value !== locale || workbookCommandParamsSignature(raw) !== signature) throw new Error('求解参数或数字地区已更改。')
      for (const address of addresses) api.assertCanViewRange(unitId, address.sheetId, solverCellRange(address))
      for (const address of options.changingCells) { api.assertCanEditWorksheet(unitId, address.sheetId); api.assertCanEditRange(unitId, address.sheetId, solverCellRange(address)) }
      // Solver settings belong to the objective sheet and are persisted together.
      api.assertCanEditWorksheet(unitId, options.objective.sheetId)
      for (const query of queries) query.access.assertCurrent?.()
      guard?.()
    }
    assertCurrent(); solverCells(workbook, options)
    const clock = createWorkbookFormulaClock(), output = await runSheetSolver(workbook, options, runtime,
      { client, unitId, revision, userId, locale, clock, custom, assertCurrent })
    assertCurrent()
    const accepted = await acceptSheetSolver(structuredClone(output), runtime) && output.state.feasible
    assertCurrent()
    if (!accepted) {
      if (runtime.saveSettingsOnDecline !== true) return { ...output, accepted: false, changed: false }
      const candidate = cloneModel(workbook); writeSheetSolverSettings(candidate, options); assertCurrent()
      const changed = api.commitWorkbookCandidate(unitId, '规划求解参数', candidate, { recalculate: false, preserveStyleInheritance: true, assertCurrent })
      return { ...output, accepted: false, changed }
    }
    const candidate = cloneModel(workbook)
    options.changingCells.forEach((address, index) => {
      const sheet = candidate.sheets.find(sheet => sheet.id === address.sheetId)!, key = `${address.row}:${address.column}`
      sheet.cells[key] = applyCellValue(sheet.cells[key], address.row, address.column, output.values[index]!, candidate, sheet)
    })
    writeSheetSolverSettings(candidate, options)
    setWorkbookFormulaClock(candidate, clock)
    for (const sheetId of new Set(options.changingCells.map(cell => cell.sheetId))) assertSheetRangeChangedValuesValid(workbook.sheets.find(sheet => sheet.id === sheetId)!, candidate, sheetId, { userId, region: locale })
    const prepared = await api.prepareWorkbookCandidate(candidate, { recalculate: true, previous: workbook, expectedRevision: revision,
      signal: runtime.signal, timeoutMs: runtime.timeoutMs, assertCurrent })
    prepared.assertCurrent(); assertCurrent()
    const value = (address: SolverOptions['objective']) => {
      const cell = prepared.workbook.sheets.find(sheet => sheet.id === address.sheetId)?.cells[`${address.row}:${address.column}`]
      const value = cell?.value === '' ? 0 : cell?.value ?? 0
      if (typeof value !== 'number' || !Number.isFinite(value)) throw new Error('完整依赖重算没有返回有限数值。')
      return value
    }
    const tolerance = options.precision, objective = value(options.objective)
    if (output.state.objective === null || Math.abs(objective - output.state.objective) > Math.max(tolerance, 1e-9) * Math.max(1, Math.abs(objective))) throw new Error('完整依赖重算与求解试算不一致。')
    for (const constraint of options.constraints) {
      const difference = value(constraint.left) - (typeof constraint.right === 'number' ? constraint.right : value(constraint.right))
      if (constraint.relation === '=' ? Math.abs(difference) > tolerance : constraint.relation === '<=' ? difference > tolerance : difference < -tolerance) throw new Error('完整依赖重算后约束不成立，已取消提交。')
    }
    if (options.optimize === 'value' && Math.abs(objective - options.targetValue) > tolerance) throw new Error('完整依赖重算后未达到目标值。')
    options.changingCells.forEach((address, index) => {
      const sheet = prepared.workbook.sheets.find(sheet => sheet.id === address.sheetId)!, cell = sheet.cells[`${address.row}:${address.column}`]
      if (cell?.formula || value(address) !== output.values[index]) throw new Error('完整依赖重算改变了可变单元格，已取消提交。')
      if (options.nonNegative && value(address) < -tolerance) throw new Error('完整依赖重算后变量不满足非负精度。')
    })
    for (const sheetId of new Set(options.changingCells.map(cell => cell.sheetId))) assertSheetRangeChangedValuesValid(workbook.sheets.find(sheet => sheet.id === sheetId)!, prepared.workbook, sheetId, { userId, region: locale })
    const changed = api.commitWorkbookCandidate(unitId, '规划求解', prepared.workbook,
      { preserveStyleInheritance: true, recalculate: false, assertCurrent: () => { prepared.assertCurrent(); assertCurrent() } })
    const published = api.getWorkbookModel(unitId), publishedRevision = api.getWorkbookRevision(unitId)
    if (changed) for (const sheetId of new Set(options.changingCells.map(cell => cell.sheetId))) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: unitId, sheetId,
      ranges: options.changingCells.filter(cell => cell.sheetId === sheetId).map(cell => ({ unitId, sheetId, startRow: cell.row, endRow: cell.row, startColumn: cell.column, endColumn: cell.column })) }),
      () => api.currentUserId === userId && api.getWorkbookModel(unitId) === published && api.getWorkbookRevision(unitId) === publishedRevision
        && publishedRevision === revision + 1 && api.editor.history.units[unitId] === history)
    return { ...output, accepted: true, changed }
  }, { asynchronous: true })
  const open = api.registerCommand<SheetRangeCommandInput, boolean>(OPEN_SHEET_SOLVER_OPERATION, input => {
    const target = resolveSheetRangeCommandTarget(api, input), range = target.ranges[0]
    if (target.ranges.length !== 1 || !range || range.startRow !== range.endRow || range.startCol !== range.endCol) throw new Error('请选择一个目标单元格。')
    api.assertCanViewRange(target.unitId, target.sheetId, range)
    return openSheetSolverEditor(api, target.unitId, { unitId: target.unitId, sheetId: target.sheetId, range })
  })
  return { dispose: () => { resetSettings.dispose(); saveSettings.dispose(); command.dispose(); open.dispose(); disposeSheetSolverEditors(api) } }
}
