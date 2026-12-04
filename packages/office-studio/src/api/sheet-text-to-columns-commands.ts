import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { SheetRangeCommandInput } from '../features/sheet-workbench/sheet-range-command.ts'
import { normalizeSheetCommandRange, sheetRangeCommandInputRanges } from '../features/sheet-workbench/sheet-range-command.ts'
import { applySheetTextToColumns, normalizeSheetTextToColumnsOptions, planSheetTextToColumns,
  type SheetTextToColumnsOptions } from '../features/sheet-workbench/sheet-text-to-columns.ts'
import { assertSheetRangeChangedValuesValid } from '../features/sheet-workbench/sheet-range-editor-validation.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { sheetDataQuery } from './sheet-data-query.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'

export const SHEET_TEXT_TO_COLUMNS_COMMAND = 'sheet.command.split-text-to-columns'
export interface SheetTextToColumnsCommandInput extends SheetRangeCommandInput, SheetTextToColumnsOptions { expectedRevision?: number }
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
    'treatMultipleDelimitersAsOne', 'expectedRevision'], '文本分列命令参数')
  const range = plainFields(input.range, ['startRow', 'endRow', 'startCol', 'endCol', 'startColumn', 'endColumn', 'rangeType', 'unitId', 'sheetId'], '文本分列源范围')
  if (range.startCol !== undefined && range.startColumn !== undefined && range.startCol !== range.startColumn
    || range.endCol !== undefined && range.endColumn !== undefined && range.endCol !== range.endColumn) throw new TypeError('文本分列源范围的列坐标不一致。')
  numberField(range.rangeType, '源范围类型'); stringField(range.unitId, '源工作簿标识'); stringField(range.sheetId, '源工作表标识')
  const normalized = normalizeSheetCommandRange({ startRow: coordinate(range.startRow), endRow: coordinate(range.endRow),
    startCol: coordinate(range.startCol ?? range.startColumn), endCol: coordinate(range.endCol ?? range.endColumn) })
  if (normalized.startCol !== normalized.endCol) throw new RangeError('文本分列的源范围必须位于同一列。')
  if (input.treatMultipleDelimitersAsOne !== undefined && typeof input.treatMultipleDelimitersAsOne !== 'boolean') throw new TypeError('合并连续分隔符选项必须是布尔值。')
  const options = normalizeSheetTextToColumnsOptions({ delimiter: numberField(input.delimiter, '分隔符'),
    customDelimiter: stringField(input.customDelimiter, '自定义分隔符'), treatMultipleDelimitersAsOne: input.treatMultipleDelimitersAsOne })
  if (input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId) throw new TypeError('文本分列的工作表标识不一致。')
  const result: SheetTextToColumnsCommandInput = { ...options, range: normalized, unitId: stringField(input.unitId, '工作簿标识'),
    sheetId: stringField(input.sheetId, '工作表标识'), subUnitId: stringField(input.subUnitId, '工作表标识'),
    expectedRevision: numberField(input.expectedRevision, '工作簿版本') }
  if (range.unitId !== undefined && range.unitId !== result.unitId
    || range.sheetId !== undefined && range.sheetId !== (result.sheetId ?? result.subUnitId)) throw new TypeError('文本分列源范围与命令标识不一致。')
  sheetRangeCommandInputRanges(result)
  if (result.expectedRevision !== undefined && (!Number.isSafeInteger(result.expectedRevision) || result.expectedRevision < 0)) throw new TypeError('文本分列的工作簿版本无效。')
  return result
}
export function registerSheetTextToColumnsCommands(api: OfficeStudio): Disposable {
  return api.registerCommand<unknown, boolean>(SHEET_TEXT_TO_COLUMNS_COMMAND, raw => {
    const guard = workbookCommandGuard(raw), input = sheetTextToColumnsCommandInput(raw), signature = workbookCommandParamsSignature(raw)
    guard?.()
    const target = resolveSheetRangeCommandTarget(api, input), query = sheetDataQuery(api, target.unitId, target.sheetId),
      revision = api.getWorkbookRevision(target.unitId), userId = api.currentUserId, historyOwner = api.editor.history.units[target.unitId]
    if (input.expectedRevision !== undefined && input.expectedRevision !== revision) throw new Error('工作簿已更改，请重新选择文本分列范围。')
    const assertCurrent = () => {
      guard?.(); query.access.assertCurrent?.()
      if (workbookCommandParamsSignature(raw) !== signature) throw new Error('文本分列参数已更改，请重试。')
    }
    const plan = planSheetTextToColumns(target.sheet, target.ranges[0]!, input, query.access)
    const assertAllowed = () => {
      assertCurrent(); api.assertCanEditWorksheet(target.unitId, target.sheetId)
      for (const range of plan.affected) { api.assertCanViewRange(target.unitId, target.sheetId, range); api.assertCanEditRange(target.unitId, target.sheetId, range) }
      assertCurrent()
    }
    assertAllowed()
    if (!plan.destination) return false
    const changed = api.commitWorkbook(target.unitId, '文本分列', candidate => {
      assertAllowed()
      const sheet = candidate.sheets.find(value => value.id === target.sheetId)
      if (!sheet) throw new Error('文本分列的目标工作表已关闭。')
      applySheetTextToColumns(sheet, plan, userId)
      assertSheetRangeChangedValuesValid(target.sheet, candidate, target.sheetId, { userId, region: api.regionalSettings.region.value })
    }, { preserveStyleInheritance: true, assertCurrent: assertAllowed })
    const published = api.getWorkbookModel(target.unitId), publishedRevision = api.getWorkbookRevision(target.unitId)
    if (changed) api.publishObserverEvent('SheetValueChanged', () => ({ workbookId: target.unitId, sheetId: target.sheetId,
      ranges: plan.affected.map(range => ({ unitId: target.unitId, sheetId: target.sheetId, startRow: range.startRow,
        endRow: range.endRow, startColumn: range.startCol, endColumn: range.endCol })) }), () => api.currentUserId === userId
          && api.getWorkbookModel(target.unitId) === published && api.getWorkbookRevision(target.unitId) === publishedRevision
          && publishedRevision === revision + 1 && api.editor.history.units[target.unitId] === historyOwner)
    return changed
  })
}
