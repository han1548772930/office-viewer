import type { CellRange } from '../../domain/model.ts'
import type { SheetPrintAxisRange, SheetPrintFitPages, SheetPrintHeaderFooter, SheetPrintLayoutConfig, SheetPrintMargin, SheetPrintRenderConfig, SheetPrintSettings, SheetPrintSheetSettings } from '../../domain/sheet-print.ts'
import { SHEET_PRINT_AREAS, SHEET_PRINT_DIRECTIONS, SHEET_PRINT_SCALES, SHEET_PRINT_ALIGNS, SHEET_PRINT_MARGINS, SHEET_PRINT_FREEZE, SHEET_PRINT_HEADER_FOOTER, SHEET_PRINT_FIT_MAX_PAGES } from '../../domain/sheet-print.ts'
import { normalizeSheetWatermark } from '../sheet-watermark/sheet-watermark-model.ts'

export const SHEET_PRINT_SETTINGS_MAX_BYTES = 32 * 1024 * 1024
export const SHEET_PRINT_PAPER_SIZES = Object.freeze({ A3: { w: 1123, h: 1587 }, A4: { w: 794, h: 1124 }, A5: { w: 559, h: 794 }, B4: { w: 944, h: 1344 }, B5: { w: 665, h: 944 },
  Executive: { w: 696, h: 1008 }, Folio: { w: 816, h: 1248 }, Legal: { w: 816, h: 1344 }, Letter: { w: 816, h: 1056 }, Statement: { w: 528, h: 816 }, Tabloid: { w: 1056, h: 1632 } })
export const SHEET_PRINT_MARGIN_PRESETS: Readonly<Record<Exclude<SheetPrintLayoutConfig['margin'], 'Custom'>, SheetPrintMargin>> = Object.freeze({
  Normal: { left: 53, right: 53, top: 56, bottom: 56 }, Narrow: { left: 19, right: 19, top: 56, bottom: 56 },
  Wide: { left: 75, right: 75, top: 75, bottom: 75 }, None: { left: 0, right: 0, top: 0, bottom: 0 },
})
export const SHEET_PRINT_EMPTY_HEADER_FOOTER: Readonly<SheetPrintHeaderFooter> = Object.freeze({ topLeft: '', topCenter: '', topRight: '', bottomLeft: '', bottomCenter: '', bottomRight: '' })
export const SHEET_PRINT_DEFAULT_LAYOUT: Readonly<SheetPrintLayoutConfig> = Object.freeze<SheetPrintLayoutConfig>({ area: 'CurrentSheet', subUnitIds: [], paperSize: 'A4', direction: 'Portrait', scale: 'Origin', customScale: 1,
  freeze: ['Row', 'Column'], margin: 'Normal', maxRowsEachPage: null, maxColumnsEachPage: null, marginCustom: { top: 0, right: 0, bottom: 0, left: 0 }, pageOrder: 'overThenDown' })
export const SHEET_PRINT_DEFAULT_RENDER: Readonly<SheetPrintRenderConfig> = Object.freeze<SheetPrintRenderConfig>({ gridlines: true, hAlign: 'Middle', vAlign: 'Start', headerFooter: [],
  headerFooterSetting: { ...SHEET_PRINT_EMPTY_HEADER_FOOTER }, isCustomHeaderFooter: false, rowColumnHeadings: false, includeHiddenRows: false, includeHiddenColumns: false })
export class SheetPrintError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(`${code}: ${message}`);
    this.code = code;
     this.name = 'SheetPrintError' }
}
function invalid(message = '打印设置无效。'): never { throw new SheetPrintError('SHEET_PRINT_INVALID', message) }
const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
function object(value: unknown, allowed?: readonly string[]): asserts value is Record<string, unknown> {
  if (!record(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value)) || Object.getOwnPropertySymbols(value).length
    || Object.values(Object.getOwnPropertyDescriptors(value)).some(field => !field.enumerable || !('value' in field))
    || allowed && Object.keys(value).some(key => !allowed.includes(key))) invalid()
}
function json(value: unknown): void {
  let nodes = 0; const visiting = new Set<object>()
  const visit = (entry: unknown, depth: number, key = ''): void => {
    if (++nodes > 100_000 || depth > 32) throw new SheetPrintError('SHEET_PRINT_LIMIT', '打印配置超过结构预算。')
    if (typeof entry === 'string') { for (const char of entry) { const code = char.codePointAt(0)!; if (code >= 0xd800 && code <= 0xdfff) invalid('打印文字须为有效UTF-16。') }; return }
    if (entry === null || typeof entry === 'boolean' || typeof entry === 'number' && (Number.isFinite(entry) || entry === Infinity && ['maxRowsEachPage', 'maxColumnsEachPage'].includes(key))) return
    if (typeof entry !== 'object' || !entry || visiting.has(entry)) invalid('打印配置必须为有限、无环普通JSON。')
    if (!Array.isArray(entry)) object(entry)
    else if (Object.getOwnPropertySymbols(entry).length || Object.keys(entry).length !== entry.length || Object.keys(entry).some(key => !/^(?:0|[1-9]\d*)$/.test(key))
      || Object.entries(Object.getOwnPropertyDescriptors(entry)).some(([key, field]) => key !== 'length' && (!field.enumerable || !('value' in field)))) invalid()
    visiting.add(entry)
    for (const [key, child] of Object.entries(entry)) { visit(key, depth + 1); visit(child, depth + 1, key) }
    visiting.delete(entry)
  }
  visit(value, 0)
  if (new TextEncoder().encode(JSON.stringify(value)).byteLength > SHEET_PRINT_SETTINGS_MAX_BYTES) throw new SheetPrintError('SHEET_PRINT_LIMIT', '打印配置超过32MiB。')
}
function number(value: unknown, min: number, max: number, integer = false): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max || integer && !Number.isSafeInteger(value)) invalid('打印数值超出有效范围。')
  return value
}
function text(value: unknown, maximum = 16384): string { if (typeof value !== 'string' || value.length > maximum) invalid('打印文本超长或类型错误。'); return value }
function boolean(value: unknown): boolean { if (typeof value !== 'boolean') invalid(); return value }
function member<T extends string>(value: unknown, values: readonly T[]): T { if (!values.includes(value as T)) invalid('未知打印选项。'); return value as T }
function list<T extends string>(value: unknown, values: readonly T[]): T[] {
  if (!Array.isArray(value) || value.some(item => !values.includes(item)) || new Set(value).size !== value.length) invalid('打印选项数组无效。')
  return [...value]
}
function count(value: unknown, maximum: number): number | null { return value === null || value === Infinity ? null : number(value, 1, maximum, true) }
function margin(raw: unknown): SheetPrintMargin {
  object(raw, ['top', 'right', 'bottom', 'left'])
  return { top: number(raw.top, 0, 5000), right: number(raw.right, 0, 5000), bottom: number(raw.bottom, 0, 5000), left: number(raw.left, 0, 5000) }
}
export function normalizeSheetPrintRange(raw: unknown): CellRange {
  json(raw); object(raw, ['startRow', 'endRow', 'startCol', 'endCol', 'startColumn', 'endColumn'])
  if (raw.startCol !== undefined && raw.startColumn !== undefined && raw.startCol !== raw.startColumn || raw.endCol !== undefined && raw.endColumn !== undefined && raw.endCol !== raw.endColumn) invalid('打印区域列坐标冲突。')
  const startRow = number(raw.startRow, 0, 1048575, true), endRow = number(raw.endRow, startRow, 1048575, true),
    startCol = number(raw.startCol ?? raw.startColumn, 0, 16383, true), endCol = number(raw.endCol ?? raw.endColumn, startCol, 16383, true)
  return { startRow, endRow, startCol, endCol }
}
const layoutKeys = ['area', 'subUnitIds', 'paperSize', 'direction', 'scale', 'customScale', 'fitToPages', 'freeze', 'margin', 'pageSizeCustom', 'maxRowsEachPage', 'maxColumnsEachPage', 'marginCustom', 'pageOrder']
const renderKeys = ['gridlines', 'hAlign', 'vAlign', 'headerFooter', 'headerFooterSetting', 'isCustomHeaderFooter', 'watermark', 'rowColumnHeadings', 'includeHiddenRows', 'includeHiddenColumns']
export function normalizeSheetPrintLayout(value: unknown, validatePage = true): SheetPrintLayoutConfig {
  json(value); object(value, layoutKeys)
  const raw = { ...SHEET_PRINT_DEFAULT_LAYOUT, ...value }
  if (!Array.isArray(raw.subUnitIds) || raw.subUnitIds.length > 2048) invalid('打印工作表目标过多。')
  const subUnitIds = raw.subUnitIds.map(item => {
    if (typeof item === 'string') { if (!item.trim()) invalid('打印工作表ID为空。'); return text(item, 1024) }
    object(item, ['id', 'range']); const id = text(item.id, 1024); if (!id.trim()) invalid('打印工作表ID为空。')
    return { id, range: normalizeSheetPrintRange(item.range) }
  })
  let custom: { w: number; h: number } | undefined
  if (raw.pageSizeCustom !== undefined) { object(raw.pageSizeCustom, ['w', 'h']); custom = { w: number(raw.pageSizeCustom.w, 100, 10000), h: number(raw.pageSizeCustom.h, 100, 10000) } }
  let fitToPages: SheetPrintFitPages | undefined
  if (raw.fitToPages !== undefined) {
    object(raw.fitToPages, ['width', 'height'])
    fitToPages = { width: number(raw.fitToPages.width, 0, SHEET_PRINT_FIT_MAX_PAGES, true), height: number(raw.fitToPages.height, 0, SHEET_PRINT_FIT_MAX_PAGES, true) }
    if (!fitToPages.width && !fitToPages.height) invalid('至少一个方向须设定目标页数。')
  }
  const result: SheetPrintLayoutConfig = { area: member(raw.area, Object.values(SHEET_PRINT_AREAS)), subUnitIds,
    paperSize: member(raw.paperSize, Object.keys(SHEET_PRINT_PAPER_SIZES) as Array<keyof typeof SHEET_PRINT_PAPER_SIZES>), direction: member(raw.direction, Object.values(SHEET_PRINT_DIRECTIONS)),
    scale: member(raw.scale, Object.values(SHEET_PRINT_SCALES)), customScale: number(raw.customScale, .01, 4), freeze: list(raw.freeze, Object.values(SHEET_PRINT_FREEZE)),
    margin: member(raw.margin, Object.values(SHEET_PRINT_MARGINS)), marginCustom: margin(raw.marginCustom), maxRowsEachPage: count(raw.maxRowsEachPage, 1048576),
    maxColumnsEachPage: count(raw.maxColumnsEachPage, 16384), pageOrder: member(raw.pageOrder, ['downThenOver', 'overThenDown']),
    ...(custom ? { pageSizeCustom: custom } : {}), ...(fitToPages ? { fitToPages } : {}) }
  const page = sheetPrintPageSize(result), margins = sheetPrintMargins(result)
  if (validatePage && (margins.left + margins.right >= page.w || margins.top + margins.bottom >= page.h)) invalid('页边距须保留正的可打印区域。')
  return result
}
export function sheetPrintFitPages(layout: SheetPrintLayoutConfig): SheetPrintFitPages | undefined {
  switch (layout.scale) {
    case 'FitPages': return layout.fitToPages ?? { width: 1, height: 0 }
    case 'FitWidth': return { width: 1, height: 0 }
    case 'FitHeight': return { width: 0, height: 1 }
    case 'FitPage': return { width: 1, height: 1 }
    default: return undefined
  }
}
export function normalizeSheetPrintRender(value: unknown): SheetPrintRenderConfig {
  json(value); object(value, renderKeys); const raw = { ...SHEET_PRINT_DEFAULT_RENDER, ...value }
  object(raw.headerFooterSetting, Object.keys(SHEET_PRINT_EMPTY_HEADER_FOOTER))
  const headerFooterSetting: SheetPrintHeaderFooter = { topLeft: text(raw.headerFooterSetting.topLeft), topCenter: text(raw.headerFooterSetting.topCenter), topRight: text(raw.headerFooterSetting.topRight),
    bottomLeft: text(raw.headerFooterSetting.bottomLeft), bottomCenter: text(raw.headerFooterSetting.bottomCenter), bottomRight: text(raw.headerFooterSetting.bottomRight) }
  return { gridlines: boolean(raw.gridlines), hAlign: member(raw.hAlign, Object.values(SHEET_PRINT_ALIGNS)), vAlign: member(raw.vAlign, Object.values(SHEET_PRINT_ALIGNS)),
    headerFooter: list(raw.headerFooter, Object.values(SHEET_PRINT_HEADER_FOOTER)), headerFooterSetting, isCustomHeaderFooter: boolean(raw.isCustomHeaderFooter),
    rowColumnHeadings: boolean(raw.rowColumnHeadings), includeHiddenRows: boolean(raw.includeHiddenRows), includeHiddenColumns: boolean(raw.includeHiddenColumns),
    ...(raw.watermark === undefined ? {} : { watermark: raw.watermark === null ? null : normalizeSheetWatermark(raw.watermark) }) }
}
function axisRange(raw: unknown, maximum: number): SheetPrintAxisRange {
  object(raw, ['start', 'end']); const start = number(raw.start, 0, maximum, true)
  return { start, end: number(raw.end, start, maximum, true) }
}
function breaks(raw: unknown, maximum: number): number[] {
  if (!Array.isArray(raw) || raw.length > 10000) invalid('手动分页点无效或过多。')
  return [...new Set(raw.map(value => number(value, 1, maximum, true)))].sort((a, b) => a - b)
}
export function normalizeSheetPrintSettings(value: unknown): SheetPrintSettings {
  json(value); object(value, ['version', 'layout', 'render', 'sheets']); if (value.version !== 1) invalid('未知打印配置版本。')
  const result: SheetPrintSettings = { version: 1, layout: normalizeSheetPrintLayout(value.layout ?? {}), render: normalizeSheetPrintRender(value.render ?? {}) }
  if (value.sheets !== undefined) {
    object(value.sheets); if (Object.keys(value.sheets).length > 2048) invalid('打印工作表配置过多。')
    const sheets: Record<string, SheetPrintSheetSettings> = Object.create(null)
    for (const [id, entry] of Object.entries(value.sheets)) {
      if (!id.trim() || id.length > 1024) invalid('打印工作表ID无效。')
      object(entry, ['layout', 'render', 'printAreas', 'repeatRows', 'repeatColumns', 'rowBreaks', 'columnBreaks', 'firstPageNumber', 'printErrors', 'cellComments', 'blackAndWhite', 'draft'])
      const setting: SheetPrintSheetSettings = {}
      if (entry.layout !== undefined) {
        object(entry.layout, layoutKeys.filter(key => key !== 'area' && key !== 'subUnitIds'))
        const normalized = normalizeSheetPrintLayout({ ...result.layout, ...entry.layout })
        setting.layout = Object.fromEntries(Object.keys(entry.layout).map(key => [key, normalized[key as keyof SheetPrintLayoutConfig]]))
      }
      if (entry.render !== undefined) {
        object(entry.render, renderKeys); const normalized = normalizeSheetPrintRender({ ...result.render, ...entry.render })
        setting.render = Object.fromEntries(Object.keys(entry.render).map(key => [key, normalized[key as keyof SheetPrintRenderConfig]]))
      }
      if (entry.printAreas !== undefined) {
        if (!Array.isArray(entry.printAreas) || entry.printAreas.length > 1024) invalid('打印区域过多。')
        setting.printAreas = entry.printAreas.map(normalizeSheetPrintRange)
      }
      if (entry.repeatRows !== undefined) setting.repeatRows = axisRange(entry.repeatRows, 1048575)
      if (entry.repeatColumns !== undefined) setting.repeatColumns = axisRange(entry.repeatColumns, 16383)
      if (entry.rowBreaks !== undefined) setting.rowBreaks = breaks(entry.rowBreaks, 1048575)
      if (entry.columnBreaks !== undefined) setting.columnBreaks = breaks(entry.columnBreaks, 16383)
      if (entry.blackAndWhite !== undefined) setting.blackAndWhite = boolean(entry.blackAndWhite)
      if (entry.draft !== undefined) setting.draft = boolean(entry.draft)
      if (entry.cellComments !== undefined) setting.cellComments = member(entry.cellComments, ['none', 'asDisplayed', 'atEnd'] as const)
      if (entry.printErrors !== undefined) setting.printErrors = member(entry.printErrors, ['displayed', 'blank', 'dash', 'NA'] as const)
      if (entry.firstPageNumber !== undefined) setting.firstPageNumber = number(entry.firstPageNumber, 1, 32767, true)
      sheets[id] = setting
    }
    result.sheets = sheets
  }
  json(result); return result
}
export function createSheetPrintSettings(): SheetPrintSettings { return normalizeSheetPrintSettings({ version: 1 }) }
export function sheetPrintPageSize(layout: SheetPrintLayoutConfig): { w: number; h: number } {
  if (layout.pageSizeCustom) return { ...layout.pageSizeCustom }
  const paper = SHEET_PRINT_PAPER_SIZES[layout.paperSize]
  return layout.direction === 'Landscape' ? { w: Math.max(paper.w, paper.h), h: Math.min(paper.w, paper.h) } : { w: Math.min(paper.w, paper.h), h: Math.max(paper.w, paper.h) }
}
export function sheetPrintMargins(layout: SheetPrintLayoutConfig): SheetPrintMargin { return { ...(layout.margin === 'Custom' ? layout.marginCustom : SHEET_PRINT_MARGIN_PRESETS[layout.margin]) } }
