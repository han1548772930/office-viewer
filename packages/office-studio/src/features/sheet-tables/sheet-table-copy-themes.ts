import type { SheetRangeThemeStyle, SheetTableModel, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { conditionalFormatUtf8Size } from '../conditional-formatting/conditional-format-source-budget.ts'
import { normalizeSheetRangeThemeStyle } from '../sheet-workbench/sheet-range-theme-style.ts'
import { normalizeSheetTableColumnPublicSource } from './sheet-table-column-source.ts'
import { sheetTableThemeByName, SHEET_TABLE_BUILTIN_THEME_NAMES } from './sheet-table-style.ts'
import { SHEET_BUILTIN_RANGE_THEME_NAMES } from '../sheet-workbench/sheet-range-theme-presets.ts'

export function assertCopiedTableThemes(value: unknown): asserts value is Record<string, SheetRangeThemeStyle> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).length > 4096) throw new TypeError('TABLE_THEME_COPY_INVALID: 表格主题目录无效。')
  if (![Object.prototype, null].includes(Object.getPrototypeOf(value)) || Object.getOwnPropertySymbols(value).length
    || Object.values(Object.getOwnPropertyDescriptors(value)).some(descriptor => !descriptor.enumerable || !('value' in descriptor))) throw new TypeError('TABLE_THEME_COPY_INVALID: 主题目录必须使用普通JSON数据属性。')
  for (const [name, theme] of Object.entries(value)) {
    normalizeSheetTableColumnPublicSource({ dataType: 'none', meta: { theme }, style: {} })
    if (!name.trim() || name.length > 255 || !theme || typeof theme !== 'object' || Array.isArray(theme) || theme.name !== name) throw new TypeError('TABLE_THEME_COPY_INVALID: 主题名称与定义不一致。')
    normalizeSheetRangeThemeStyle(theme)
  }
  if (conditionalFormatUtf8Size(JSON.stringify(value), 16 * 1024 * 1024) > 16 * 1024 * 1024) throw new RangeError('TABLE_THEME_COPY_LIMIT: 表格主题依赖超过16MiB。')
}

/** Capture catalog consumers; independent inline/native sources remain owned
 * by their table and must not acquire a same-name catalog binding. */
export function captureTableThemeDependencies(workbook: Pick<WorkbookModel, 'rangeThemes'>, tables: readonly SheetTableModel[]): Record<string, SheetRangeThemeStyle> {
  const result: Record<string, SheetRangeThemeStyle> = Object.create(null)
  for (const table of tables) {
    if (table.styleDefinition || table.nativeStyleSource || !Object.hasOwn(workbook.rangeThemes ?? {}, table.styleName)) continue
    result[table.styleName] = cloneModel(workbook.rangeThemes![table.styleName]!)
  }
  assertCopiedTableThemes(result)
  return result
}

/** The caller owns a candidate. One mapping is shared by every copied table;
 * foreign catalogs keep independent identity even when definitions are equal. */
export function importTableThemeDependencies(candidate: Pick<WorkbookModel, 'rangeThemes'>,
  dependencies: Readonly<Record<string, SheetRangeThemeStyle>>, sameWorkbook: boolean): Map<string, string> {
  assertCopiedTableThemes(dependencies)
  const used = new Set([...Object.keys(candidate.rangeThemes ?? {}), ...SHEET_TABLE_BUILTIN_THEME_NAMES, ...SHEET_BUILTIN_RANGE_THEME_NAMES].map(name => name.toLowerCase()))
  const result = new Map<string, string>()
  for (const [name, theme] of Object.entries(dependencies)) {
    if (sameWorkbook && Object.hasOwn(candidate.rangeThemes ?? {}, name) && JSON.stringify(candidate.rangeThemes![name]) === JSON.stringify(theme)) { result.set(name, name); continue }
    let mapped = name, suffix = 1
    while (used.has(mapped.toLowerCase())) { const tail = `_copy${suffix++}`; mapped = `${name.slice(0, 255 - tail.length)}${tail}` }
    used.add(mapped.toLowerCase()); result.set(name, mapped)
    candidate.rangeThemes ??= Object.create(null)
    Object.defineProperty(candidate.rangeThemes, mapped, { value: { ...cloneModel(theme), name: mapped }, enumerable: true, writable: true, configurable: true })
  }
  assertCopiedTableThemes(candidate.rangeThemes ?? {})
  return result
}

export function remapCopiedTableTheme(table: SheetTableModel, names: ReadonlyMap<string, string>): void {
  if (!table.styleDefinition && !table.nativeStyleSource) table.styleName = names.get(table.styleName) ?? table.styleName
}

export function assertCopiedTableThemeBinding(table: SheetTableModel, source: Pick<WorkbookModel, 'rangeThemes'>, target: Pick<WorkbookModel, 'rangeThemes'>): void {
  if (!table.styleDefinition && !table.nativeStyleSource && !sheetTableThemeByName(table.styleName, source)
    && Object.hasOwn(target.rangeThemes ?? {}, table.styleName)) throw new TypeError(`TABLE_THEME_COPY_MISSING: 找不到源表格主题${table.styleName}，不能绑定目标同名主题。`)
}
