import type { SheetRangeThemeStyle, SheetTableNativeStyleSource, WorkbookModel } from '../domain/model.ts'
import { conditionalFormatUtf8Size } from '../features/conditional-formatting/conditional-format-source-budget.ts'
import { normalizeSheetRangeThemeStyle } from '../features/sheet-workbench/sheet-range-theme-style.ts'

export interface WorkbookTableThemeSourceBudget { bytes: number }
const object = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
function name(value: string): void {
  if (!value.trim() || [...value].length > 255 || value.length > 1024 || /[\u0000-\u001f\u007f-\u009f]/u.test(value)
    || /[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/u.test(value)) throw new TypeError('TABLE_THEME_CATALOG_INVALID: 主题名称无效。')
}

/** Tables and unreferenced native styles consume the same retained XML budget. */
export function normalizeWorkbookNativeTableTheme(value: unknown, budget: WorkbookTableThemeSourceBudget): SheetTableNativeStyleSource {
  if (!object(value) || typeof value.styleXml !== 'string' || !value.styleXml || !Array.isArray(value.differentialFormatsXml)
    || value.differentialFormatsXml.length > 4096) throw new TypeError('TABLE_THEME_INVALID: 原生表格样式来源无效。')
  const dxfs = Array.from<unknown, string>(value.differentialFormatsXml, item => {
    if (typeof item !== 'string' || !item) throw new TypeError('TABLE_THEME_INVALID: 无效DXF。')
    return item
  })
  let bytes = conditionalFormatUtf8Size(value.styleXml, 16 * 1024 * 1024)
  for (const dxf of dxfs) bytes += conditionalFormatUtf8Size(dxf, 16 * 1024 * 1024)
  if (bytes > 16 * 1024 * 1024) throw new RangeError('TABLE_THEME_LIMIT: 原生表格样式来源超过字节预算。')
  let themeXml: string | undefined
  if (value.themeXml !== undefined) {
    if (typeof value.themeXml !== 'string' || !value.themeXml) throw new TypeError('TABLE_THEME_INVALID: 表格主题来源无效。')
    const length = conditionalFormatUtf8Size(value.themeXml, 16 * 1024 * 1024)
    if (length > 16 * 1024 * 1024) throw new RangeError('TABLE_THEME_LIMIT: 表格主题来源超过字节预算。')
    bytes += length; themeXml = value.themeXml
  }
  let indexedColors: string[] | undefined
  if (value.indexedColors !== undefined) {
    if (!Array.isArray(value.indexedColors) || value.indexedColors.length > 256) throw new TypeError('TABLE_THEME_INVALID: 表格索引调色板无效。')
    indexedColors = Array.from<unknown, string>(value.indexedColors, item => {
      if (typeof item !== 'string' || !/^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(item)) throw new TypeError('TABLE_THEME_INVALID: 表格颜色值无效。')
      return item
    })
  }
  if (budget.bytes + bytes > 64 * 1024 * 1024) throw new RangeError('TABLE_THEME_LIMIT: 原生表格样式来源超过总字节预算。')
  budget.bytes += bytes
  return { styleXml: value.styleXml, differentialFormatsXml: dxfs, ...(themeXml ? { themeXml } : {}), ...(indexedColors ? { indexedColors } : {}) }
}

export function normalizeWorkbookNativeTableThemes(value: unknown, budget: WorkbookTableThemeSourceBudget): WorkbookModel['nativeTableThemes'] {
  if (value === undefined) return undefined
  if (!object(value) || Object.keys(value).length > 4096) throw new TypeError('TABLE_THEME_CATALOG_INVALID: 原生样式目录无效。')
  const seen = new Set<string>()
  return Object.fromEntries(Object.entries(value).map(([key, source]) => {
    name(key)
    if (seen.has(key.toLowerCase())) throw new TypeError('TABLE_THEME_CATALOG_INVALID: 原生样式名称重复。')
    seen.add(key.toLowerCase())
    return [key, normalizeWorkbookNativeTableTheme(source, budget)]
  }))
}

/** Only the Rust reader admits a catalog against current native style proofs.
 * This boundary validates typed author data and restores its explicit order. */
export function normalizeWorkbookTableThemes(value: unknown, order: unknown): WorkbookModel['rangeThemes'] {
  if (value === undefined && order === undefined) return undefined
  if (!object(value) || Object.keys(value).length > 4096) throw new TypeError('TABLE_THEME_CATALOG_INVALID: 主题目录无效。')
  if (conditionalFormatUtf8Size(JSON.stringify(value), 16 * 1024 * 1024) > 16 * 1024 * 1024) throw new RangeError('TABLE_THEME_CATALOG_LIMIT: 主题目录超过16MiB。')
  const keys = Object.keys(value), names = order === undefined ? keys : order
  if (!Array.isArray(names) || names.length !== keys.length || names.some(key => typeof key !== 'string' || !Object.hasOwn(value, key))
    || new Set(names).size !== names.length) throw new TypeError('TABLE_THEME_CATALOG_INVALID: 主题顺序与目录不一致。')
  const entries: Array<[string, SheetRangeThemeStyle]> = Array.from(names, key => {
    if (typeof key !== 'string') throw new TypeError('TABLE_THEME_CATALOG_INVALID: 无效主题名称。')
    name(key)
    const raw = value[key]
    if (!object(raw) || raw.name !== key || conditionalFormatUtf8Size(JSON.stringify(raw), 1024 * 1024) > 1024 * 1024) throw new TypeError('TABLE_THEME_CATALOG_INVALID: 主题定义与目录不一致。')
    return [key, normalizeSheetRangeThemeStyle(raw)]
  })
  return Object.fromEntries(entries)
}
