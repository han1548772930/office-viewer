import type { SheetCellStylePatch, SheetRangeThemeStyle, SheetTableModel } from '../../domain/model.ts'
import { SHEET_BUILTIN_RANGE_THEMES } from '../sheet-workbench/sheet-range-theme-presets.ts'
import { composeSheetRangeThemeSections } from '../sheet-workbench/sheet-range-theme-resolver.ts'
import colors from './sheet-table-theme-colors.json'

export interface SheetTableStyleContext { tables?: readonly SheetTableModel[]; rangeThemes?: Readonly<Record<string, SheetRangeThemeStyle>> }
export interface SheetTableStyleSheet extends SheetTableStyleContext { id?: string }
const border = () => ({ style: 'thin', color: 'rgb(95,101,116)' })
const presets: SheetRangeThemeStyle[] = colors.map(({ name, header, first, second, last, text }) => ({
  name, headerRowStyle: { fill: header, font: { color: text }, border: { top: border() } },
  headerColumnStyle: { border: { left: border() } }, firstRowStyle: { fill: first }, secondRowStyle: { fill: second },
  lastRowStyle: { fill: last, border: { bottom: border() } }, lastColumnStyle: { border: { right: border() } },
}))
function freeze<T>(value: T): T {
  if (value && typeof value === 'object') { for (const child of Object.values(value)) freeze(child); Object.freeze(value) }
  return value
}
export const SHEET_TABLE_BUILTIN_THEMES: Readonly<Record<string, SheetRangeThemeStyle>> = freeze(Object.fromEntries(presets.map(theme => [theme.name, theme])))
export const SHEET_TABLE_BUILTIN_THEME_NAMES: readonly string[] = Object.freeze(presets.map(theme => theme.name))
export function sheetTableThemeByName(name: string, context: SheetTableStyleContext = {}): SheetRangeThemeStyle | undefined {
  return Object.hasOwn(SHEET_TABLE_BUILTIN_THEMES, name) ? SHEET_TABLE_BUILTIN_THEMES[name]
    : Object.hasOwn(SHEET_BUILTIN_RANGE_THEMES, name) ? SHEET_BUILTIN_RANGE_THEMES[name]
      : context.rangeThemes && Object.hasOwn(context.rangeThemes, name) ? context.rangeThemes[name] : undefined
}
/** Absence preserves fixed theme semantics; explicit choices control emphasis
 * while keeping the physical outer border. Rust emits a table-specific variant. */
export function sheetTableColumnOptionStyle(style: SheetCellStylePatch | null | undefined, enabled: boolean | undefined): SheetCellStylePatch | null | undefined {
  if (enabled === undefined) return style
  if (!enabled) return style?.border ? { border: style.border } : undefined
  return { ...style, font: { ...style?.font, bold: style?.font?.bold ?? true } }
}
/** Table geometry derives its styles; no direct cell formatting is authored.
 * Unknown imported Office styles retain their existing source and cell styles. */
export function resolveSheetTableStyle(sheet: SheetTableStyleSheet, row: number, col: number, context: SheetTableStyleContext = {}): SheetCellStylePatch | undefined {
  const table = (context.tables ?? sheet.tables)?.find(table => table.sheetId === sheet.id && row >= table.range.startRow && row <= table.range.endRow
    && col >= table.range.startCol && col <= table.range.endCol)
  if (!table) return undefined
  const theme = table.styleDefinition ?? (table.nativeStyleSource ? undefined : sheetTableThemeByName(table.styleName, { rangeThemes: context.rangeThemes ?? sheet.rangeThemes }))
  if (!theme) return undefined
  const offset = row - table.range.startRow + Number(!table.showHeaderRow), column = col - table.range.startCol
  const rowStyle = table.showRowStripes !== false ? offset % 2 ? theme.firstRowStyle : theme.secondRowStyle : undefined
  const firstColumnStripe = theme.firstColumnStyle === undefined ? theme.firstRowStyle : theme.firstColumnStyle
  const secondColumnStripe = theme.secondColumnStyle === undefined ? theme.secondRowStyle : theme.secondColumnStyle
  const columnStyle = table.showColumnStripes ? column % 2 ? firstColumnStripe : secondColumnStripe : undefined
  return composeSheetRangeThemeSections([theme.wholeStyle, rowStyle, columnStyle,
    column === 0 ? sheetTableColumnOptionStyle(theme.headerColumnStyle, table.showFirstColumn) : undefined,
    col === table.range.endCol ? sheetTableColumnOptionStyle(theme.lastColumnStyle, table.showLastColumn) : undefined,
    table.showHeaderRow && row === table.range.startRow ? theme.headerRowStyle : undefined,
    row === table.range.endRow ? theme.lastRowStyle : undefined])
}
