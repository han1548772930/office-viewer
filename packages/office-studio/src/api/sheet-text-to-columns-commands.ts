import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { SheetRangeCommandInput } from '../features/sheet-workbench/sheet-range-command.ts'
import { normalizeSheetCommandRange, sheetRangeCommandInputRanges } from '../features/sheet-workbench/sheet-range-command.ts'
import { applySheetTextToColumns, normalizeSheetTextToColumnsOptions, planSheetTextToColumns,
  sheetTextToColumnsOverwriteCount, type SheetTextToColumnsOptions, type SheetTextToColumnsPlan } from '../features/sheet-workbench/sheet-text-to-columns.ts'
import { planSheetTextToColumnsAsync, type SheetTextToColumnsAsyncOptions } from '../features/sheet-workbench/sheet-text-to-columns-async.ts'
import type { OfficeComputeClient } from '../compute/client.ts'
import { createComputeDeadline } from '../compute/deadline.ts'
import { OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION, openSheetTextToColumnsEditor, disposeSheetTextToColumnsEditors } from './sheet-text-to-columns-editors.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { sheetDataQuery } from './sheet-data-query.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'

export const SHEET_TEXT_TO_COLUMNS_COMMAND = 'sheet.command.split-text-to-columns'
export const SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND = `${SHEET_TEXT_TO_COLUMNS_COMMAND}-async`
export interface SheetTextToColumnsCommandInput extends SheetRangeCommandInput, SheetTextToColumnsOptions { expectedRevision?: number; allowOverwrite?: boolean }
const runtimes = new WeakMap<object, SheetTextToColumnsAsyncOptions>()
export function bindSheetTextToColumnsRuntime<T extends object>(input: T, runtime: SheetTextToColumnsAsyncOptions): T { runtimes.set(input, runtime); return input }
export class SheetTextToColumnsOverwriteError extends Error {
  readonly code = 'SHEET_TEXT_TO_COLUMNS_OVERWRITE'
  readonly count: number
  constructor(count: number) { super(`分列结果将覆盖右侧 ${count} 个非空单元格，请确认后继续。`);
    this.count = count
     this.name = 'SheetTextToColumnsOverwriteError' }
}
function plainFields(value: unknown, fields: readonly string[], label: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length) throw new TypeError(`${label}必须是普通对象。`)
  const result: Record<string, unknown> = {}
  for (const [key, property] of Object.entries(Object.getOwnPropertyDescriptors(value))) {
    if (!fields.includes(key) || !property.enumerable || !('value' in property)) throw new TypeError(`${label}包含无效字段或访问器。`)
    result[key] = property.value
  }
  return result
}
function numberField(value: unknown, label: string): number | undefined {
  if (value !== undefined && typeof value !== 'number') throw new TypeError(`${label}必须是数字。`)
  return value
}
function stringField(value: unknown, label: string): string | undefined {
  if (value !== undefined && typeof value !== 'string') throw new TypeError(`${label}必须是文本。`)
  return value
}
function coordinate(value: unknown): number {
  if (typeof value !== 'number') throw new TypeError('文本分列源范围坐标必须是数字。')
  return value
}
/** Use this before observer signatures as well as dispatch: no accessor is
 * evaluated while normalizing the serializable command DTO. */
export function sheetTextToColumnsCommandInput(value: unknown): SheetTextToColumnsCommandInput {
  const input = plainFields(value, ['unitId', 'sheetId', 'subUnitId', 'range', 'delimiter', 'customDelimiter',
    'treatMultipleDelimitersAsOne', 'textQualifier', 'detectNumbers', 'decimalSeparator', 'groupSeparator', 'colonDelimiter', 'expectedRevision', 'allowOverwrite'], '文本分列命令参数')
  const range = plainFields(input.range, ['startRow', 'endRow', 'startCol', 'endCol', 'startColumn', 'endColumn', 'rangeType', 'unitId', 'sheetId'], '文本分列源范围')
  if (range.startCol !== undefined && range.startColumn !== undefined && range.startCol !== range.startColumn
    || range.endCol !== undefined && range.endColumn !== undefined && range.endCol !== range.endColumn) throw new TypeError('文本分列源范围的列坐标不一致。')
  numberField(range.rangeType, '源范围类型'); stringField(range.unitId, '源工作簿标识'); stringField(range.sheetId, '源工作表标识')
  const normalized = normalizeSheetCommandRange({ startRow: coordinate(range.startRow), endRow: coordinate(range.endRow),
    startCol: coordinate(range.startCol ?? range.startColumn), endCol: coordinate(range.endCol ?? range.endColumn) })
  if (normalized.startCol !== normalized.endCol) throw new RangeError('文本分列的源范围必须位于同一列。')
  if (input.treatMultipleDelimitersAsOne !== undefined && typeof input.treatMultipleDelimitersAsOne !== 'boolean') throw new TypeError('合并连续分隔符选项必须是布尔值。')
  if (input.allowOverwrite !== undefined && typeof input.allowOverwrite !== 'boolean') throw new TypeError('覆盖确认必须是布尔值。')
  if (input.detectNumbers !== undefined && typeof input.detectNumbers !== 'boolean') throw new TypeError('识别数字选项必须是布尔值。')
  if (input.colonDelimiter !== undefined && typeof input.colonDelimiter !== 'boolean') throw new TypeError('冒号分隔符选项必须是布尔值。')
  const textQualifier = stringField(input.textQualifier, '文本限定符')
  if (textQualifier !== undefined && textQualifier !== '' && textQualifier !== '"' && textQualifier !== "'") throw new TypeError('文本限定符无效。')
  const options = normalizeSheetTextToColumnsOptions({ delimiter: numberField(input.delimiter, '分隔符'),
    customDelimiter: stringField(input.customDelimiter, '自定义分隔符'), treatMultipleDelimitersAsOne: input.treatMultipleDelimitersAsOne, textQualifier,
    detectNumbers: input.detectNumbers, decimalSeparator: stringField(input.decimalSeparator, '小数分隔符'), groupSeparator: stringField(input.groupSeparator, '千位分隔符'),
    colonDelimiter: input.colonDelimiter })
  if (input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId) throw new TypeError('文本分列的工作表标识不一致。')
  const result: SheetTextToColumnsCommandInput = { ...options, range: normalized, unitId: stringField(input.unitId, '工作簿标识'),
    sheetId: stringField(input.sheetId, '工作表标识'), subUnitId: stringField(input.subUnitId, '工作表标识'),
    expectedRevision: numberField(input.expectedRevision, '工作簿版本'), ...(input.allowOverwrite === undefined ? {} : { allowOverwrite: input.allowOverwrite }) }
  if (range.unitId !== undefined && range.unitId !== result.unitId
    || range.sheetId !== undefined && range.sheetId !== (result.sheetId ?? result.subUnitId)) throw new TypeError('文本分列源范围与命令标识不一致。')
  sheetRangeCommandInputRanges(result)
  if (result.expectedRevision !== undefined && (!Number.isSafeInteger(result.expectedRevision) || result.expectedRevision < 0)) throw new TypeError('文本分列的工作簿版本无效。')
  return result
}
export function registerSheetTextToColumnsCommands(api: OfficeStudio, client: OfficeComputeClient): Disposable {
  const prepare = (raw: unknown) => {
    const guard = workbookCommandGuard(raw), input = sheetTextToColumnsCommandInput(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const target = resolveSheetRangeCommandTarget(api, input), query = sheetDataQuery(api, target.unitId, target.sheetId),
      revision = api.getWorkbookRevision(target.unitId), userId = api.currentUserId, historyOwner = api.editor.history.units[target.unitId]
    if (input.expectedRevision !== undefined && input.expectedRevision !== revision) throw new Error('工作簿已更改，请重新选择文本分列范围。')
    const assertCurrent = () => {
      guard?.(); query.access.assertCurrent?.()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('文本分列参数已更改，请重试。')
    }
    const runtime = raw !== null && typeof raw === 'object' ? runtimes.get(raw) : undefined
    const assertAllowed = (plan?: SheetTextToColumnsPlan) => {
      runtime?.signal?.throwIfAborted()
      assertCurrent(); api.assertCanEditWorksheet(target.unitId, target.sheetId)
      api.assertCanViewRange(target.unitId, target.sheetId, target.ranges[0]!)
      for (const range of plan?.affected ?? []) { api.assertCanViewRange(target.unitId, target.sheetId, range); api.assertCanEditRange(target.unitId, target.sheetId, range) }
      assertCurrent()
    }
    assertAllowed()
    return { target, input, query, revision, userId, historyOwner, assertAllowed, runtime }
  }
  const publish = (prepared: ReturnType<typeof prepare>, plan: SheetTextToColumnsPlan, maxWrites?: number): boolean => {
    const { target, input, revision, userId, historyOwner, assertAllowed } = prepared
    assertAllowed(plan)
    if (!plan.destination) return false
    const overwrite = sheetTextToColumnsOverwriteCount(target.sheet, plan)
    if (overwrite && !input.allowOverwrite) throw new SheetTextToColumnsOverwriteError(overwrite)
    const changed = api.commitWorkbook(target.unitId, '文本分列', candidate => {
      assertAllowed(plan)
      const sheet = candidate.sheets.find(value => value.id === target.sheetId)
      if (!sheet) throw new Error('文本分列的目标工作表已关闭。')
      applySheetTextToColumns(sheet, plan, userId, maxWrites, candidate)
      assertSheetRangeChangedValuesValid(target.sheet, candidate, target.sheetId, { userId, region: api.regionalSettings.region.value })
    }, { preserveStyleInheritance: true, assertCurrent: () => assertAllowed(plan) })
    const published = api.getWorkbookModel(target.unitId), publishedRevision = api.getWorkbookRevision(target.unitId)
    if (changed) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: target.unitId, sheetId: target.sheetId,
      ranges: plan.affected.map(range => ({ unitId: target.unitId, sheetId: target.sheetId, startRow: range.startRow,
        endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }), () => api.currentUserId === userId
          && api.getWorkbookModel(target.unitId) === published && api.getWorkbookRevision(target.unitId) === publishedRevision
          && publishedRevision === revision + 1 && api.editor.history.units[target.unitId] === historyOwner)
    return changed
  }
  const sync = api.registerCommand<unknown, boolean>(SHEET_TEXT_TO_COLUMNS_COMMAND, raw => {
    const prepared = prepare(raw)
    return publish(prepared, planSheetTextToColumns(prepared.target.sheet, prepared.target.ranges[0]!, prepared.input, prepared.query.access))
  })
  const async = api.registerCommand<unknown, boolean>(SHEET_TEXT_TO_COLUMNS_ASYNC_COMMAND, async raw => {
    const prepared = prepare(raw)
    const { target, input, query, revision, runtime, assertAllowed } = prepared
    const deadline = createComputeDeadline(runtime?.timeoutMs)
    const assertWithinDeadline = (plan?: SheetTextToColumnsPlan) => { deadline.check(); assertAllowed(plan); deadline.check() }
    const plan = await planSheetTextToColumnsAsync(target.sheet, target.ranges[0]!, input, {
      ...runtime, unitId: target.unitId, revision, client, deadline, access: { ...query.access, assertCurrent: () => assertWithinDeadline() },
    })
    return publish({ ...prepared, assertAllowed: assertWithinDeadline }, plan, Math.min(16_000_000, Math.floor(client.memoryBudgetBytes / 256)))
  }, { asynchronous: true })
  const open = api.registerCommand<unknown, boolean>(OPEN_SHEET_TEXT_TO_COLUMNS_OPERATION, raw => {
    const prepared = prepare(raw)
    return openSheetTextToColumnsEditor(api, prepared.target.unitId, { ...prepared.input, unitId: prepared.target.unitId,
      sheetId: prepared.target.sheetId, expectedRevision: prepared.revision })
  })
  return { dispose: () => { sync.dispose(); async.dispose(); open.dispose(); disposeSheetTextToColumnsEditors(api) } }
}
