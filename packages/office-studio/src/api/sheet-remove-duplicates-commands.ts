import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { createComputeDeadline } from '../compute/deadline.ts'
import type { SheetRangeCommandInput } from '../features/sheet-workbench/sheet-range-command.ts'
import { normalizeSheetCommandRange, sheetRangeCommandInputRanges } from '../features/sheet-workbench/sheet-range-command.ts'
import { sheetRemoveDuplicatesScope, planSheetRemoveDuplicates, applySheetRemoveDuplicates,
  type SheetRemoveDuplicatesOptions, type SheetRemoveDuplicatesRuntime, type SheetRemoveDuplicatesResult } from '../features/sheet-workbench/sheet-remove-duplicates.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { sheetDataQuery } from './sheet-data-query.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { OPEN_SHEET_REMOVE_DUPLICATES_OPERATION, openSheetRemoveDuplicatesEditor, disposeSheetRemoveDuplicatesEditors } from './sheet-remove-duplicates-editors.ts'

export const SHEET_REMOVE_DUPLICATES_COMMAND = 'sheet.command.remove-duplicates'
export interface SheetRemoveDuplicatesCommandInput extends SheetRangeCommandInput, SheetRemoveDuplicatesOptions { expectedRevision?: number }
const runtimes = new WeakMap<object, SheetRemoveDuplicatesRuntime>()
export function bindSheetRemoveDuplicatesRuntime<T extends object>(input: T, runtime: SheetRemoveDuplicatesRuntime): T { runtimes.set(input, runtime); return input }
function plain(value: unknown, fields: readonly string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length) throw new TypeError('删除重复项参数必须是普通对象。')
  const result: Record<string, unknown> = {}
  for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(value))) {
    if (!fields.includes(key) || !descriptor.enumerable || !('value' in descriptor)) throw new TypeError('删除重复项参数含无效字段或访问器。')
    result[key] = descriptor.value
  }
  return result
}
export function sheetRemoveDuplicatesCommandInput(raw: unknown): SheetRemoveDuplicatesCommandInput {
  const value = plain(raw, ['unitId', 'sheetId', 'subUnitId', 'range', 'columns', 'hasHeader', 'expectedRevision'])
  const range = plain(value.range, ['startRow', 'endRow', 'startCol', 'endCol', 'startColumn', 'endColumn'])
  for (const key of ['startRow', 'endRow', 'startCol', 'endCol', 'startColumn', 'endColumn']) if (range[key] !== undefined && typeof range[key] !== 'number') throw new TypeError('删除重复项范围坐标必须是数字。')
  if (range.startCol !== undefined && range.startColumn !== undefined && range.startCol !== range.startColumn
    || range.endCol !== undefined && range.endColumn !== undefined && range.endCol !== range.endColumn) throw new TypeError('删除重复项范围的列坐标不一致。')
  for (const key of ['unitId', 'sheetId', 'subUnitId']) if (value[key] !== undefined && typeof value[key] !== 'string') throw new TypeError('删除重复项的文档标识必须是文本。')
  if (value.sheetId !== undefined && value.subUnitId !== undefined && value.sheetId !== value.subUnitId) throw new TypeError('删除重复项的工作表标识不一致。')
  if (value.hasHeader !== undefined && typeof value.hasHeader !== 'boolean') throw new TypeError('标题行选项必须是布尔值。')
  if (value.expectedRevision !== undefined && (typeof value.expectedRevision !== 'number' || !Number.isSafeInteger(value.expectedRevision) || value.expectedRevision < 0)) throw new TypeError('删除重复项版本无效。')
  let columns: number[] | undefined
  if (value.columns !== undefined) {
    if (!Array.isArray(value.columns) || value.columns.length < 1 || value.columns.length > 16_384) throw new TypeError('请至少选择一个键列。')
    const rawColumns = value.columns
    if (Object.getPrototypeOf(rawColumns) !== Array.prototype || Object.getOwnPropertySymbols(rawColumns).length
      || Object.entries(Object.getOwnPropertyDescriptors(rawColumns)).some(([key, descriptor]) => key !== 'length'
        && (!/^(0|[1-9]\d*)$/.test(key) || Number(key) >= rawColumns.length || !descriptor.enumerable || !('value' in descriptor)))) {
      throw new TypeError('删除重复项的键列必须是普通数字数组。')
    }
    columns = []
    for (let i = 0; i < value.columns.length; i++) {
      const descriptor = Object.getOwnPropertyDescriptor(value.columns, String(i))
      if (!descriptor || !('value' in descriptor) || typeof descriptor.value !== 'number' || !Number.isSafeInteger(descriptor.value)
        || descriptor.value < 0 || descriptor.value >= 16_384) throw new TypeError('删除重复项的键列无效。')
      columns.push(descriptor.value)
    }
    if (new Set(columns).size !== columns.length) throw new TypeError('删除重复项的键列不能重复。')
  }
  const input: SheetRemoveDuplicatesCommandInput = {
    unitId: value.unitId as string | undefined, sheetId: value.sheetId as string | undefined, subUnitId: value.subUnitId as string | undefined,
    range: normalizeSheetCommandRange({ startRow: range.startRow as number, endRow: range.endRow as number,
      startCol: (range.startCol ?? range.startColumn) as number, endCol: (range.endCol ?? range.endColumn) as number }),
    columns, hasHeader: value.hasHeader as boolean | undefined, expectedRevision: value.expectedRevision as number | undefined,
  }
  sheetRangeCommandInputRanges(input)
  return input
}
export function registerSheetRemoveDuplicatesCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const prepare = (raw: unknown) => {
    const guard = workbookCommandGuard(raw), input = sheetRemoveDuplicatesCommandInput(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const target = resolveSheetRangeCommandTarget(api, input), query = sheetDataQuery(api, target.unitId, target.sheetId)
    const revision = api.getWorkbookRevision(target.unitId), userId = api.currentUserId, history = api.editor.history.units[target.unitId]
    const locale = api.regionalSettings.region.value
    if (input.expectedRevision !== undefined && input.expectedRevision !== revision) throw new Error('工作簿已更改，请重新打开删除重复项。')
    const scope = sheetRemoveDuplicatesScope(target.workbook, target.sheet, target.ranges[0]!, input)
    const runtime = raw && typeof raw === 'object' ? runtimes.get(raw) : undefined
    const assertAllowed = () => {
      runtime?.signal?.throwIfAborted(); guard?.(); query.access.assertCurrent?.()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('删除重复项的参数已更改，请重新操作。')
      if (api.regionalSettings.region.value !== locale) throw new Error('数字显示地区已更改，请重新执行删除重复项。')
      api.assertCanEditWorksheet(target.unitId, target.sheetId)
      api.assertCanViewRange(target.unitId, target.sheetId, scope.range); api.assertCanEditRange(target.unitId, target.sheetId, scope.range)
      query.access.assertCurrent?.(); guard?.()
    }
    assertAllowed()
    return { target, query, input, revision, userId, history, scope, runtime, assertAllowed }
  }
  const command = api.registerCommand<unknown, SheetRemoveDuplicatesResult>(SHEET_REMOVE_DUPLICATES_COMMAND, async raw => {
    const prepared = prepare(raw), { target, query, revision, userId, history, scope, runtime } = prepared
    const deadline = createComputeDeadline(runtime?.timeoutMs)
    const assertAllowed = () => { deadline.check(); prepared.assertAllowed(); deadline.check() }
    const plan = await planSheetRemoveDuplicates(target.workbook, target.sheet, scope, { ...runtime, unitId: target.unitId,
      revision, client, deadline, locale: api.regionalSettings.region.value, access: { ...query.access, assertCurrent: assertAllowed } })
    assertAllowed()
    const changed = plan.removedCount > 0 && api.commitWorkbook(target.unitId, '删除重复项', candidate => {
      assertAllowed(); applySheetRemoveDuplicates(candidate, target.sheetId, plan, userId)
      assertSheetRangeChangedValuesValid(target.sheet, candidate, target.sheetId, { userId, region: api.regionalSettings.region.value })
    }, { preserveStyleInheritance: true, assertCurrent: assertAllowed })
    const published = api.getWorkbookModel(target.unitId), publishedRevision = api.getWorkbookRevision(target.unitId)
    if (changed) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: target.unitId, sheetId: target.sheetId, ranges: [{
      unitId: target.unitId, sheetId: target.sheetId, startRow: scope.range.startRow, endRow: scope.range.endRow,
      startColumn: scope.range.startCol, endColumn: scope.range.endCol,
    }] }), () => api.currentUserId === userId && api.getWorkbookModel(target.unitId) === published
      && api.getWorkbookRevision(target.unitId) === publishedRevision && publishedRevision === revision + 1 && api.editor.history.units[target.unitId] === history)
    return { changed, removedCount: plan.removedCount, remainingCount: plan.retained.length, range: { ...scope.range } }
  }, { asynchronous: true })
  const open = api.registerCommand<unknown, boolean>(OPEN_SHEET_REMOVE_DUPLICATES_OPERATION, raw => {
    const { target, input, revision } = prepare(raw)
    return openSheetRemoveDuplicatesEditor(api, target.unitId, { ...input, unitId: target.unitId, sheetId: target.sheetId, expectedRevision: revision })
  })
  return { dispose: () => { command.dispose(); open.dispose(); disposeSheetRemoveDuplicatesEditors(api) } }
}
