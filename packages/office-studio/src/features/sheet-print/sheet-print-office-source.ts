import type { WorkbookModel } from '../../domain/model.ts'
import type { SheetPrintHeaderFooter, SheetPrintSettings } from '../../domain/sheet-print.ts'
import { readNativePrintHeader } from '../../parser/workbookPrintHeader.ts'
import type { WorkbookNativePrintSource } from '../../parser/workbookPrintSettings.ts'

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
function same(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true
  if (Array.isArray(left) && Array.isArray(right)) return left.length === right.length && left.every((value, index) => same(value, right[index]))
  if (!record(left) || !record(right)) return false
  return Object.keys(left).length === Object.keys(right).length && Object.entries(left).every(([key, value]) => Object.hasOwn(right, key) && same(value, right[key]))
}
/** A native field that the browser cannot interpret remains explicit until
 * the user supplies a different supported setting for that same field. */
export function unresolvedSheetPrintSource(workbook: WorkbookModel, sheetId: string, settings: SheetPrintSettings, nativeHeaderReady = false, usesPrintArea = true, legacyErrorsResolved = false): string[] {
  const sheet = workbook.sheets.find(sheet => sheet.id === sheetId), source = sheet?.metadata?.printOfficeSource
  const local = settings.sheets?.[sheetId]
  const metadata = record(source) ? source : {}
  const codes = new Set<unknown>(Array.isArray(metadata.unresolved) ? metadata.unresolved : [])
  // Until device rendering is supported, avoid silently printing a colour/full
  // quality substitute. Only an explicit reset may clear a native request.
  for (const [key, code] of [['blackAndWhite', 'SHEET_PRINT_NATIVE_BLACKANDWHITE'], ['draft', 'SHEET_PRINT_NATIVE_DRAFT']] as const) {
    if (local?.[key] === true) codes.add(code)
    if (local?.[key] === false) codes.delete(code)
  }
  if (local?.cellComments !== undefined) codes.delete('SHEET_PRINT_NATIVE_CELL_COMMENTS')
  const rawBaseline = metadata.diagnosticBaseline ?? metadata.baseline
  const baseline = record(rawBaseline) ? rawBaseline : {}, perSheet = settings.sheets?.[sheetId]
  const layout = { ...settings.layout, ...perSheet?.layout }, render = { ...settings.render, ...perSheet?.render }
  const changed = (group: 'layout' | 'render', keys: readonly string[]): boolean => {
    if (!record(baseline[group])) return false
    const before = baseline[group], after: Record<string, unknown> = group === 'layout' ? layout : render
    return keys.some(key => !same(before[key], after[key]))
  }
  const localChanged = (keys: readonly string[]): boolean => keys.some(key => !same(baseline[key], perSheet?.[key as keyof NonNullable<typeof perSheet>]))
  return [...codes].filter((code): code is string => typeof code === 'string').filter(code => {
    if (code === 'SHEET_PRINT_NATIVE_COMMENTS_ERRORS') return !legacyErrorsResolved
    if (code === 'SHEET_PRINT_PAPER_SIZE_UNMAPPED') return !changed('layout', ['paperSize', 'pageSizeCustom'])
    if (code === 'SHEET_PRINT_NATIVE_MULTI_PAGE_FIT') return !changed('layout', ['scale', 'customScale', 'fitToPages'])
    if (code === 'SHEET_PRINT_NATIVE_DYNAMIC_AREA') return usesPrintArea && !localChanged(['printAreas'])
    if (code === 'SHEET_PRINT_NATIVE_DYNAMIC_TITLES') return !localChanged(['repeatRows', 'repeatColumns']) && !changed('layout', ['freeze'])
    if (code === 'SHEET_PRINT_NATIVE_PARTIAL_BREAK') return !localChanged(['rowBreaks', 'columnBreaks'])
    if (['SHEET_PRINT_NATIVE_RICH_HEADER', 'SHEET_PRINT_NATIVE_PAGE_VARIANT_HEADER'].includes(code)) return !nativeHeaderReady && !changed('render', ['headerFooter', 'headerFooterSetting', 'isCustomHeaderFooter'])
    return true
  })
}

export function sheetPrintNativeHeader(workbook: WorkbookModel, sheetId: string, settings: SheetPrintSettings, includeCustomEdits = false) {
  const source = workbook.sheets.find(sheet => sheet.id === sheetId)?.metadata?.printOfficeSource
  if (!record(source) || !record(source.native) || !Array.isArray(source.unresolved)) return undefined
  const baseline = source.diagnosticBaseline ?? source.baseline, render = { ...settings.render, ...settings.sheets?.[sheetId]?.render }
  if (!record(baseline) || !record(baseline.render)) return undefined
  const before = baseline.render
  const edited: Partial<SheetPrintHeaderFooter> = {}
  if (['headerFooter', 'headerFooterSetting', 'isCustomHeaderFooter'].some(key => !same(before[key], render[key as keyof typeof render]))) {
    if (!includeCustomEdits || before.isCustomHeaderFooter !== true || !render.isCustomHeaderFooter || !record(before.headerFooterSetting)) return undefined
    for (const key of ['topLeft', 'topCenter', 'topRight', 'bottomLeft', 'bottomCenter', 'bottomRight'] as const) {
      if (before.headerFooterSetting[key] !== render.headerFooterSetting[key]) edited[key] = render.headerFooterSetting[key]
    }
  }
  const native = source.native as unknown as WorkbookNativePrintSource
  const header = readNativePrintHeader(source.nativeHeaderFooter, native)
  return header ? { header, native, edited } : undefined
}
