import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import type { CellRange } from '../domain/model.ts'
import { normalizeSheetCommandRange, sheetRangeCommandInputRanges, type SheetRangeCommandInput } from '../features/sheet-workbench/sheet-range-command.ts'
import { resolveSheetRangeCommandTarget } from './sheet-range-editor-commands.ts'
import { applySheetAxisCustomMetadata, applySheetCustomMetadata, applySheetRangeCustomMetadata, normalizeSheetAxisCustomMetadata,
  normalizeSheetCustomMetadata, normalizeSheetRangeCustomMetadata, sheetCustomMetadataScope, type SheetCustomMetadata } from '../features/sheet-workbench/sheet-custom-metadata.ts'

export const SHEET_CUSTOM_METADATA_COMMANDS = Object.freeze({
  range: 'sheet.command.set-range-custom-metadata',
  worksheet: 'sheet.command.set-worksheet-custom-metadata',
  row: 'sheet.command.set-row-custom-metadata',
  column: 'sheet.command.set-column-custom-metadata',
})
export interface SheetCustomMetadataCommandInput extends SheetRangeCommandInput {
  customMetadata?: { custom: SheetCustomMetadata } | Array<Array<{ custom: SheetCustomMetadata }>>
  custom?: SheetCustomMetadata
  index?: number
  customs?: Record<string, SheetCustomMetadata | undefined>
}

function assertCommandData(value: unknown): void {
  const active = new Set<object>()
  let work = 0
  const visit = (item: unknown, depth: number): void => {
    if (++work > 100_000 || depth > 64) throw new RangeError('自定义元数据命令超过结构预算。')
    if (item === null || item === undefined || typeof item === 'string' || typeof item === 'boolean' || typeof item === 'number' && Number.isFinite(item)) return
    if (typeof item !== 'object' || active.has(item) || Object.getOwnPropertySymbols(item).length
      || !Array.isArray(item) && ![Object.prototype, null].includes(Object.getPrototypeOf(item))) throw new TypeError('自定义元数据命令必须是无环普通数据。')
    active.add(item)
    try {
      for (const [key, property] of Object.entries(Object.getOwnPropertyDescriptors(item))) {
        if (Array.isArray(item) && key === 'length') continue
        if (!property.enumerable || !('value' in property)) throw new TypeError('自定义元数据命令不能包含访问器或隐藏字段。')
        visit(property.value, depth + 1)
      }
    } finally { active.delete(item) }
  }
  visit(value, 0)
}

/** Use before observer signatures as well as dispatch, so rejected accessors never execute during a DTO walk. */
export function sheetCustomMetadataCommandInput(commandId: string, value: unknown): SheetCustomMetadataCommandInput {
  assertCommandData(value)
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))
    || Object.getOwnPropertySymbols(value).length || Object.values(Object.getOwnPropertyDescriptors(value)).some(property => !property.enumerable || !('value' in property))) {
    throw new TypeError('自定义元数据命令参数必须是普通对象。')
  }
  const input = value as SheetCustomMetadataCommandInput
  if (input.sheetId !== undefined && input.subUnitId !== undefined && input.sheetId !== input.subUnitId) throw new TypeError('自定义元数据命令的工作表标识不一致。')
  sheetRangeCommandInputRanges(input)
  if (commandId === SHEET_CUSTOM_METADATA_COMMANDS.range) {
    if (input.range === undefined || input.ranges !== undefined || input.selections !== undefined) throw new TypeError('请明确指定一个自定义元数据范围。')
    normalizeSheetRangeCustomMetadata(normalizeSheetCommandRange(input.range), input.customMetadata)
  } else if (commandId === SHEET_CUSTOM_METADATA_COMMANDS.worksheet) {
    if (!Object.hasOwn(input, 'custom') || input.customs !== undefined || input.index !== undefined) throw new TypeError('请明确指定工作表自定义元数据或 undefined 清除值。')
    normalizeSheetCustomMetadata(input.custom)
  } else {
    const axis = commandId === SHEET_CUSTOM_METADATA_COMMANDS.row ? 'row' : commandId === SHEET_CUSTOM_METADATA_COMMANDS.column ? 'column' : undefined
    if (!axis) throw new TypeError('自定义元数据命令无效。')
    if (input.customs !== undefined && (input.index !== undefined || Object.hasOwn(input, 'custom'))
      || input.customs === undefined && (input.index === undefined || !Object.hasOwn(input, 'custom'))) throw new TypeError('行列自定义元数据必须指定单个索引和值，或一个批量映射。')
    normalizeSheetAxisCustomMetadata({ rowCount: 1_048_576, columnCount: 16_384 }, axis, input.customs ?? { [input.index!]: input.custom })
  }
  return input
}

/** All custom metadata entry points capture the same owner, authorize their complete scope and publish one content transaction. */
export function registerSheetCustomMetadataCommands(api: OfficeStudio): Disposable {
  const registrations = Object.entries(SHEET_CUSTOM_METADATA_COMMANDS).map(([kind, id]) => api.registerCommand<SheetCustomMetadataCommandInput, boolean>(id, raw => {
    const input = sheetCustomMetadataCommandInput(id, raw)
    const target = resolveSheetRangeCommandTarget(api, input), revision = api.getWorkbookRevision(target.unitId), userId = api.currentUserId
    let scopes: CellRange[], payload: unknown
    if (kind === 'range') {
      if (input.range === undefined || input.ranges !== undefined || input.selections !== undefined || target.ranges.length !== 1) throw new TypeError('请明确指定一个自定义元数据范围。')
      const range = target.ranges[0]!, custom = normalizeSheetRangeCustomMetadata(range, input.customMetadata)
      payload = Array.isArray(custom) ? custom.map(row => row.map(value => ({ custom: value }))) : { custom }
      scopes = [range]
    } else if (kind === 'worksheet') {
      if (!Object.hasOwn(input, 'custom') || input.customs !== undefined || input.index !== undefined) throw new TypeError('请明确指定工作表自定义元数据或 undefined 清除值。')
      payload = normalizeSheetCustomMetadata(input.custom)
      scopes = [sheetCustomMetadataScope(target.sheet)]
    } else {
      const axis = kind === 'row' ? 'row' : 'column'
      if (input.customs !== undefined && (input.index !== undefined || Object.hasOwn(input, 'custom'))
        || input.customs === undefined && (input.index === undefined || !Object.hasOwn(input, 'custom'))) throw new TypeError('行列自定义元数据必须指定单个索引和值，或一个批量映射。')
      const customs = input.customs ?? { [input.index!]: input.custom }
      const entries = normalizeSheetAxisCustomMetadata(target.sheet, axis, customs)
      payload = Object.fromEntries(entries.map(entry => [entry.index, entry.custom]))
      scopes = entries.map(entry => sheetCustomMetadataScope(target.sheet, axis, entry.index))
    }
    const assertAllowed = () => {
      if (api.currentUserId !== userId || api.getWorkbookModel(target.unitId) !== target.workbook
        || api.getWorkbookRevision(target.unitId) !== revision || !target.workbook.sheets.includes(target.sheet)) throw new Error('自定义元数据编辑上下文已过期。')
      api.assertCanViewWorksheet(target.unitId, target.sheetId)
      api.assertCanEditWorksheet(target.unitId, target.sheetId)
      for (const range of scopes) {
        api.assertCanViewRange(target.unitId, target.sheetId, range)
        api.assertCanEditRange(target.unitId, target.sheetId, range)
      }
    }
    assertAllowed()
    return api.commitWorkbook(target.unitId, '设置自定义元数据', candidate => {
      assertAllowed()
      const sheet = candidate.sheets.find(value => value.id === target.sheetId)
      if (!sheet) throw new Error('目标工作表已关闭。')
      if (kind === 'range') applySheetRangeCustomMetadata(sheet, scopes[0]!, payload)
      else if (kind === 'worksheet') applySheetCustomMetadata(sheet, payload)
      else applySheetAxisCustomMetadata(sheet, kind === 'row' ? 'row' : 'column', payload)
    }, { preserveStyleInheritance: true, assertCurrent: assertAllowed })
  }))
  return { dispose: () => registrations.forEach(registration => registration.dispose()) }
}
