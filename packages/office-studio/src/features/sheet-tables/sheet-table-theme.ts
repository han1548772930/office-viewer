import type { CellRange, SheetRangeThemeStyle, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { compactSheetClipboardRanges } from '../sheet-workbench/sheet-clipboard-changes.ts'
import { SHEET_BUILTIN_RANGE_THEME_NAMES } from '../sheet-workbench/sheet-range-theme-presets.ts'
import { normalizeSheetRangeThemeStyle, RangeThemeStyle } from '../sheet-workbench/sheet-range-theme-style.ts'
import { assertSheetTableCommandContext } from './sheet-table-create.ts'
import { requireSheetTable, type SheetTableFilterTarget } from './sheet-table-filter.ts'
import { SHEET_TABLE_BUILTIN_THEME_NAMES } from './sheet-table-style.ts'

export const SHEET_TABLE_THEME_COMMANDS = Object.freeze({ add: 'sheet.command.add-table-theme', remove: 'sheet.command.remove-table-theme' })
export const SHEET_TABLE_CUSTOM_THEME_PREFIX = 'table-custom-'
export const SHEET_TABLE_CUSTOM_THEME_LIMIT = 11
export const SHEET_TABLE_THEME_COLOR_SECTIONS = ['headerRowStyle', 'firstRowStyle', 'secondRowStyle', 'lastRowStyle'] as const
export type SheetTableThemeColorSection = typeof SHEET_TABLE_THEME_COLOR_SECTIONS[number]
export interface AddSheetTableThemeInput extends SheetTableFilterTarget { themeStyle?: RangeThemeStyle; themeStyleJson?: unknown }
export interface RemoveSheetTableThemeInput extends SheetTableFilterTarget { themeName: string }
export interface SheetTableThemeInput extends SheetTableFilterTarget { definition?: SheetRangeThemeStyle; themeName: string }
export interface SheetTableThemePlan { workbook: WorkbookModel; affected: Record<string, CellRange[]>; themeName: string }
const contextFields = ['unitId', 'tableId', 'sheetId', 'subUnitId', 'expectedRevision', 'expectedHistoryGeneration', 'expectedUserId', 'host']
const reservedNames = new Set([...SHEET_TABLE_BUILTIN_THEME_NAMES, ...SHEET_BUILTIN_RANGE_THEME_NAMES])

function assertName(name: unknown): asserts name is string {
  if (typeof name !== 'string' || !name.trim() || name.length > 255 || /[\u0000-\u001f\u007f]/u.test(name)
    || /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(name)) throw new TypeError('自定义表格主题名称无效。')
  if (reservedNames.has(name)) throw new TypeError('内置主题名称已保留，不能覆盖或删除。')
}

/** Fixed builder DTO and the detached JSON extension share one strict boundary. */
export function sheetTableThemeInput(raw: unknown, kind: keyof typeof SHEET_TABLE_THEME_COMMANDS): SheetTableThemeInput {
  assertSheetTableCommandContext(raw)
  const input = raw as Record<string, unknown>
  if (Object.keys(input).some(key => ![...contextFields, ...(kind === 'add' ? ['themeStyle', 'themeStyleJson'] : ['themeName'])].includes(key))
    || typeof input.unitId !== 'string' || !input.unitId.trim() || typeof input.tableId !== 'string' || !input.tableId.trim()) throw new TypeError('自定义表格主题参数无效。')
  let definition: SheetRangeThemeStyle | undefined
  if (kind === 'add') {
    if ((input.themeStyle === undefined) === (input.themeStyleJson === undefined)) throw new TypeError('必须提供且只能提供一个表格主题定义。')
    if (input.themeStyle !== undefined && !(input.themeStyle instanceof RangeThemeStyle)) throw new TypeError('表格主题构建器无效。')
    definition = normalizeSheetRangeThemeStyle(input.themeStyle instanceof RangeThemeStyle ? input.themeStyle.toJson() : input.themeStyleJson)
  }
  const themeName = definition?.name ?? input.themeName
  assertName(themeName)
  return { unitId: input.unitId, tableId: input.tableId, sheetId: raw.sheetId, subUnitId: raw.subUnitId,
    expectedRevision: raw.expectedRevision, expectedHistoryGeneration: raw.expectedHistoryGeneration, expectedUserId: raw.expectedUserId, host: raw.host,
    themeName, ...(definition ? { definition } : {}) }
}

export function sheetTableCustomThemeNames(workbook: Pick<WorkbookModel, 'rangeThemes'>): string[] {
  return Object.keys(workbook.rangeThemes ?? {}).filter(name => name.startsWith(SHEET_TABLE_CUSTOM_THEME_PREFIX))
}
/** Fill gaps safely even after imported names, reordering or deleting the most recent custom theme. */
export function createSheetTableCustomTheme(workbook: Pick<WorkbookModel, 'rangeThemes'>): SheetRangeThemeStyle {
  const names = sheetTableCustomThemeNames(workbook)
  if (names.length >= SHEET_TABLE_CUSTOM_THEME_LIMIT) throw new RangeError('最多可创建 11 个自定义表格主题。')
  const indices = names.map(name => name.slice(SHEET_TABLE_CUSTOM_THEME_PREFIX.length)).filter(value => /^[1-9]\d*$/.test(value))
    .map(Number).filter(Number.isSafeInteger)
  let index = Math.max(0, ...indices) + 1
  if (!Number.isSafeInteger(index)) index = 1
  while (Object.hasOwn(workbook.rangeThemes ?? {}, `${SHEET_TABLE_CUSTOM_THEME_PREFIX}${index}`)) index++
  const border = () => ({ style: 'thin' as const, color: 'rgb(95,101,116)' })
  return { name: `${SHEET_TABLE_CUSTOM_THEME_PREFIX}${index}`, headerRowStyle: { border: { top: border() } },
    headerColumnStyle: { border: { left: border() } }, lastColumnStyle: { border: { right: border() } }, lastRowStyle: { border: { bottom: border() } } }
}

/** Fixed ColorKit brightness for opaque RGB. Keep the workbook's white backing for translucent fills. */
export function sheetTableThemeTextColor(fill: string): '#000000' | '#ffffff' {
  let red: number, green: number, blue: number, opacity = 1
  if (/^#(?:[\da-f]{3}|[\da-f]{4}|[\da-f]{6}|[\da-f]{8})$/i.test(fill)) {
    let hex = fill.slice(1)
    if (hex.length <= 4) hex = [...hex].map(value => value + value).join('')
    red = parseInt(hex.slice(0, 2), 16); green = parseInt(hex.slice(2, 4), 16); blue = parseInt(hex.slice(4, 6), 16)
    if (hex.length === 8) opacity = parseInt(hex.slice(6), 16) / 255
  } else {
    const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*(?:,\s*([\d.]+)\s*)?\)$/i.exec(fill)
    if (!rgb) return '#000000'
    red = Number(rgb[1]); green = Number(rgb[2]); blue = Number(rgb[3]); opacity = Number(rgb[4] ?? 1)
  }
  const brightness = (red * 299 + green * 587 + blue * 114) / 1000
  return brightness * opacity + 255 * (1 - opacity) < 128 ? '#ffffff' : '#000000'
}

/** ColorPicker supplies hex; replace only fill/text color while preserving authored borders and extensions. */
export function setSheetTableThemeColor(theme: SheetRangeThemeStyle, section: SheetTableThemeColorSection, color: string): SheetRangeThemeStyle {
  if (!SHEET_TABLE_THEME_COLOR_SECTIONS.includes(section) || typeof color !== 'string' || !/^#(?:[\da-f]{3}|[\da-f]{4}|[\da-f]{6}|[\da-f]{8})$/i.test(color)) throw new TypeError('表格主题颜色无效。')
  const result = cloneModel(theme)
  result[section] = { ...result[section], fill: color, font: { ...result[section]?.font, color: sheetTableThemeTextColor(color) } }
  const source = result[section]!.metadata?.sourceStyle
  if (source && typeof source === 'object' && !Array.isArray(source)) { delete (source as Record<string, unknown>).bg; delete (source as Record<string, unknown>).cl }
  return result
}

/** Catalog and every dependent selection/rule change are one detached content transaction. */
export function prepareSheetTableThemeChange(workbook: WorkbookModel, input: SheetTableThemeInput, kind: keyof typeof SHEET_TABLE_THEME_COMMANDS): SheetTableThemePlan {
  const original = requireSheetTable(workbook, input.tableId, input.sheetId ?? input.subUnitId), candidate = cloneModel(workbook)
  assertName(input.themeName)
  const catalog = workbook.rangeThemes ?? {}, exists = Object.hasOwn(catalog, input.themeName)
  if (kind === 'remove' && !exists) throw new RangeError('自定义表格主题尚未注册。')
  if (kind === 'add' && (!input.definition || input.definition.name !== input.themeName)) throw new TypeError('自定义表格主题定义与名称不一致。')
  const affected: Record<string, CellRange[]> = Object.create(null)
  const add = (sheetId: string, range: CellRange) => { (affected[sheetId] ??= []).push({ ...range }) }
  const fallback = sheetTableCustomThemeNames(workbook).find(name => name !== input.themeName) ?? SHEET_TABLE_BUILTIN_THEME_NAMES[0]!
  candidate.rangeThemes = cloneModel(Object.fromEntries(kind === 'add'
    ? exists ? Object.entries(catalog).map(([name, definition]) => [name, name === input.themeName ? cloneModel(input.definition!) : definition])
      : [...Object.entries(catalog), [input.themeName, cloneModel(input.definition!)]]
    : Object.entries(catalog).filter(([name]) => name !== input.themeName)))
  const selectedName = kind === 'add' ? input.themeName : fallback
  for (const table of candidate.tables ?? []) {
    const dependent = table.styleName === input.themeName && !table.styleDefinition && !table.nativeStyleSource
    if (table.id === original.id || dependent) {
      if (table.id === original.id || kind === 'remove') {
        table.styleName = selectedName
        delete table.styleDefinition; delete table.nativeStyleSource
      }
      add(table.sheetId, table.range)
    }
  }
  for (const sheet of candidate.sheets) {
    const rules = sheet.rangeThemeRules?.filter(rule => rule.themeName === input.themeName) ?? []
    for (const rule of rules) add(sheet.id, rule.range)
    if (kind === 'remove' && rules.length) sheet.rangeThemeRules = sheet.rangeThemeRules!.filter(rule => rule.themeName !== input.themeName)
  }
  for (const sheetId of Object.keys(affected)) affected[sheetId] = compactSheetClipboardRanges(affected[sheetId]!)
  return { workbook: candidate, affected, themeName: selectedName }
}
