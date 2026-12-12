import type { WorkbookModel } from '../domain/model.ts'
import { SHEET_PRINT_FIT_MAX_PAGES, type SheetPrintLayoutConfig, type SheetPrintSettings } from '../domain/sheet-print.ts'
import { cloneModel } from '../domain/serialization.ts'
import { normalizeSheetPrintSettings } from '../features/sheet-print/sheet-print-model.ts'
import { readNativePrintHeader, type NativePrintHeader } from './workbookPrintHeader.ts'
import { DOMParser as XmlParser } from '@xmldom/xmldom'

export interface WorkbookNativePrintSource {
  version: 1
  nodes: Partial<Record<'pageSetUpPr' | 'printOptions' | 'pageMargins' | 'pageSetup' | 'headerFooter' | 'rowBreaks' | 'colBreaks' | 'legacyDrawingHF' | 'drawingHF', string>>
  definedNames: Partial<Record<'_xlnm.Print_Area' | '_xlnm.Print_Titles', string>>
  printerSettings?: { relationshipId: string; dataBase64: string; fingerprint: string }
  headerFooterDrawing?: WorkbookPrintDrawingSource
  headerFooterDrawingml?: WorkbookPrintDrawingSource
}
export interface WorkbookPrintDrawingSource { relationshipId: string; drawingXml: string; images: Array<{
    relationshipId: string; extension: string; contentType: string; dataBase64: string; fingerprint: string; externalTarget?: string
  }> }
export interface WorkbookPrintImportPayload {
  version: 1; settings: SheetPrintSettings
  sheets: Array<{ id: string; officeSheetId: number; sheetName: string; native: WorkbookNativePrintSource; baseline: Record<string, unknown>; unresolved: string[]; nativeHeaderFooter?: NativePrintHeader | null }>
  /** Preserved source data only; stale authors never determine active printing. */
  retainedAuthors?: SheetPrintSettings[]
}
const object = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
function invalid(): never { throw new Error('SHEET_PRINT_SOURCE_INVALID: 工作表打印来源或身份映射无效。') }
function base64(value: string): boolean {
  if (value.length % 4 || /[^A-Za-z0-9+/=]/.test(value)) return false
  const first = value.indexOf('=')
  return first < 0 || first >= value.length - 2 && [...value.slice(first)].every(char => char === '=')
}
function plain(value: unknown, keys?: readonly string[]): asserts value is Record<string, unknown> {
  if (!object(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value)) || Object.getOwnPropertySymbols(value).length
    || Object.values(Object.getOwnPropertyDescriptors(value)).some(field => !field.enumerable || !('value' in field))
    || keys && Object.keys(value).some(key => !keys.includes(key))) invalid()
}
function list(value: unknown, maximum: number): asserts value is unknown[] {
  if (!Array.isArray(value) || value.length > maximum || Object.keys(value).length !== value.length || Object.getOwnPropertySymbols(value).length
    || Object.keys(value).some(key => !/^(?:0|[1-9]\d*)$/.test(key))
    || Object.entries(Object.getOwnPropertyDescriptors(value)).some(([key, field]) => key !== 'length' && (!field.enumerable || !('value' in field)))) invalid()
}
function nativeSource(raw: unknown): WorkbookNativePrintSource {
  plain(raw, ['version', 'nodes', 'definedNames', 'printerSettings', 'headerFooterDrawing', 'headerFooterDrawingml']); if (raw.version !== 1) invalid()
  plain(raw.nodes, ['pageSetUpPr', 'printOptions', 'pageMargins', 'pageSetup', 'headerFooter', 'rowBreaks', 'colBreaks', 'legacyDrawingHF', 'drawingHF'])
  plain(raw.definedNames, ['_xlnm.Print_Area', '_xlnm.Print_Titles'])
  let bytes = 0
  if (raw.printerSettings !== undefined) {
    plain(raw.printerSettings, ['relationshipId', 'dataBase64', 'fingerprint'])
    const printer = raw.printerSettings
    if (typeof printer.relationshipId !== 'string' || !printer.relationshipId || printer.relationshipId.length > 1024
      || typeof printer.dataBase64 !== 'string' || printer.dataBase64.length > Math.ceil(8 * 1024 * 1024 / 3) * 4 || !base64(printer.dataBase64)
      || typeof printer.fingerprint !== 'string' || !/^[0-9a-f]{16}$/i.test(printer.fingerprint)) invalid()
    bytes += printer.dataBase64.length
  }
  for (const field of ['headerFooterDrawing', 'headerFooterDrawingml']) if (raw[field] !== undefined) {
    const drawing = raw[field]
    plain(drawing, ['relationshipId', 'drawingXml', 'images'])
    if (typeof drawing.relationshipId !== 'string' || !drawing.relationshipId || drawing.relationshipId.length > 1024 || typeof drawing.drawingXml !== 'string') invalid()
    list(drawing.images, 1024); bytes += new TextEncoder().encode(drawing.drawingXml).byteLength
    const ids = new Set<string>()
    for (const image of drawing.images) {
      plain(image, ['relationshipId', 'extension', 'contentType', 'dataBase64', 'fingerprint', 'externalTarget'])
      if (typeof image.relationshipId !== 'string' || !image.relationshipId || image.relationshipId.length > 1024 || ids.has(image.relationshipId)
        || typeof image.extension !== 'string' || !/^[A-Za-z0-9]{1,16}$/.test(image.extension) || typeof image.contentType !== 'string'
        || typeof image.dataBase64 !== 'string' || image.dataBase64.length > Math.ceil(8 * 1024 * 1024 / 3) * 4 || !base64(image.dataBase64)
        || typeof image.fingerprint !== 'string' || !/^[0-9a-f]{16}$/i.test(image.fingerprint)) invalid()
      if (image.externalTarget !== undefined ? typeof image.externalTarget !== 'string' || !image.externalTarget || image.externalTarget.length > 16384
        || /[\u0000-\u001f]/.test(image.externalTarget) || !!image.dataBase64 || !!image.contentType
        : !image.contentType.startsWith('image/') || image.contentType.length > 256 || /[\u0000-\u001f]/.test(image.contentType)) invalid()
      ids.add(image.relationshipId); bytes += image.dataBase64.length
      if (bytes > 16 * 1024 * 1024) invalid()
    }
  }
  for (const value of [...Object.values(raw.nodes), ...Object.values(raw.definedNames)]) {
    if (typeof value !== 'string') invalid()
    bytes += new TextEncoder().encode(value).byteLength
    if (bytes > 16 * 1024 * 1024) invalid()
  }
  return cloneModel(raw) as unknown as WorkbookNativePrintSource
}
function sourceBaseline(raw: unknown): Record<string, unknown> {
  plain(raw, ['layout', 'render', 'printAreas', 'repeatRows', 'repeatColumns', 'rowBreaks', 'columnBreaks', 'firstPageNumber', 'printErrors', 'cellComments', 'blackAndWhite', 'draft'])
  const { layout, render, ...sheet } = raw
  const checked = normalizeSheetPrintSettings({ version: 1, layout, render, sheets: { source: sheet } })
  return { ...checked.sheets?.source, layout: checked.layout, render: checked.render }
}
const printNamespaces = ['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main']
function retainedPrintNode(source: unknown, name: string) {
  if (typeof source !== 'string' || source.length > 64 * 1024 || /<!DOCTYPE|<!ENTITY/i.test(source)) return undefined
  try {
    const root = new XmlParser({ onError: (_level, message) => { throw new Error(message) } }).parseFromString(source, 'application/xml').documentElement
    if (root?.localName === name && root.namespaceURI && printNamespaces.includes(root.namespaceURI)) return root
  } catch { /* Invalid native data retains its print diagnostic. */ }
  return undefined
}

/** Older snapshots reported both attributes as one issue. Resolve it only if
 * the retained pageSetup identifies the request and both values are understood. */
export function readLegacyPrintFields(source: unknown): {
  cellComments?: 'asDisplayed' | 'atEnd'; printErrors?: 'blank' | 'dash' | 'NA'
} | undefined {
  if (!object(source) || !object(source.native) || !object(source.native.nodes)
    || !Array.isArray(source.unresolved) || !source.unresolved.includes('SHEET_PRINT_NATIVE_COMMENTS_ERRORS')) return
  const setup = retainedPrintNode(source.native.nodes.pageSetup, 'pageSetup')
  if (!setup) return
  const comments = setup.getAttribute('cellComments') ?? 'none', errors = setup.getAttribute('errors') ?? 'displayed'
  if (comments !== 'none' && comments !== 'asDisplayed' && comments !== 'atEnd') return
  if (errors !== 'displayed' && errors !== 'blank' && errors !== 'dash' && errors !== 'NA') return
  if (comments === 'none' && errors === 'displayed') return
  return { ...(comments === 'none' ? {} : { cellComments: comments }), ...(errors === 'displayed' ? {} : { printErrors: errors }) }
}
export function readLegacyPrintErrors(source: unknown): 'blank' | 'dash' | 'NA' | undefined {
  const fields = readLegacyPrintFields(source)
  return fields?.cellComments ? undefined : fields?.printErrors
}

/** Recover only the flags diagnosed by the older importer. A metadata-only
 * diagnostic cannot prove what the original printer requested. */
export function readLegacyPrintFlags(source: unknown): { blackAndWhite?: boolean; draft?: boolean } {
  if (!object(source) || !object(source.native) || !object(source.native.nodes) || !Array.isArray(source.unresolved)) return {}
  const flags = [['blackAndWhite', 'SHEET_PRINT_NATIVE_BLACKANDWHITE'], ['draft', 'SHEET_PRINT_NATIVE_DRAFT']] as const
  const codes = source.unresolved
  if (!flags.some(([, code]) => codes.includes(code))) return {}
  const setup = retainedPrintNode(source.native.nodes.pageSetup, 'pageSetup')
  const result: { blackAndWhite?: boolean; draft?: boolean } = {}
  for (const [key, code] of flags) {
    if (codes.includes(code) && ['true', '1'].includes(setup?.getAttribute(key) ?? '')) result[key] = true
  }
  return result
}

/** Older snapshots retained native page counts, output flags and error modes only in XML. */
export function restoreLegacySheetPrintFit(settings: SheetPrintSettings, sheets: WorkbookModel['sheets']): SheetPrintSettings {
  let migrated = false
  for (const sheet of sheets) {
    const source = sheet.metadata?.printOfficeSource
    const flags = readLegacyPrintFlags(source)
    if (flags.blackAndWhite || flags.draft) {
      settings.sheets ??= Object.create(null) as NonNullable<SheetPrintSettings['sheets']>
      settings.sheets[sheet.id] = { ...flags, ...settings.sheets[sheet.id] }
      migrated = true
    }
    const fields = readLegacyPrintFields(source)
    if (fields) {
      settings.sheets ??= Object.create(null) as NonNullable<SheetPrintSettings['sheets']>
      settings.sheets[sheet.id] = { ...fields, ...settings.sheets[sheet.id] }
      migrated = true
    }
    if (!object(source) || !Array.isArray(source.unresolved) || !source.unresolved.includes('SHEET_PRINT_NATIVE_MULTI_PAGE_FIT')
      || !object(source.native) || !object(source.native.nodes)) continue
    const baseline = source.diagnosticBaseline ?? source.baseline
    if (!object(baseline) || !object(baseline.layout)) continue
    const local = settings.sheets?.[sheet.id], current = { ...settings.layout, ...local?.layout }
    if (current.fitToPages || current.scale !== baseline.layout.scale || current.customScale !== baseline.layout.customScale) continue
    const nodes = source.native.nodes, setup = retainedPrintNode(nodes.pageSetup, 'pageSetup'), properties = retainedPrintNode(nodes.pageSetUpPr, 'pageSetUpPr')
    if (!setup || !['1', 'true'].includes(properties?.getAttribute('fitToPage') ?? '')) continue
    const counts = ['fitToWidth', 'fitToHeight'].map(key => setup.getAttribute(key) ?? '1')
    if (counts.some(value => !/^\d+$/.test(value) || Number(value) > SHEET_PRINT_FIT_MAX_PAGES)) continue
    const [width, height] = counts.map(Number) as [number, number]
    let recovered: Partial<SheetPrintLayoutConfig>
    if (width || height) recovered = { scale: 'FitPages', fitToPages: { width, height } }
    else {
      const scale = Number(setup.getAttribute('scale') ?? '100')
      if (!Number.isInteger(scale) || scale < 1 || scale > 400) continue
      recovered = { scale: scale === 100 ? 'Origin' : 'Custom', customScale: scale / 100 }
    }
    settings.sheets ??= Object.create(null) as NonNullable<SheetPrintSettings['sheets']>
    settings.sheets[sheet.id] = { ...local, layout: { ...local?.layout, ...recovered } }
    migrated = true
  }
  return migrated ? normalizeSheetPrintSettings(settings) : settings
}
/** Parser identities belong to the package. Rebind them after normalization
 * creates this opening's document and sheet IDs, before helper-sheet removal. */
export function applyImportedWorkbookPrintSettings(workbook: WorkbookModel, raw: unknown, rawSheets: readonly unknown[]): void {
  if (raw === undefined) return
  plain(raw)
  if (!('settings' in raw)) {
    const settings = normalizeSheetPrintSettings(raw)
    const ids = new Map<string, string>()
    for (let index = 0; index < rawSheets.length; index++) {
      const source = rawSheets[index], target = workbook.sheets[index]
      if (!object(source) || !target) continue
      for (const id of [source.id, source.sheetId, source.name, target.id]) if (typeof id === 'string') {
        if (ids.has(id) && ids.get(id) !== target.id) invalid()
        ids.set(id, target.id)
      }
    }
    workbook.printSettings = rebind(settings, ids); return
  }
  plain(raw, ['version', 'settings', 'sheets', 'retainedAuthors']); if (raw.version !== 1) invalid()
  list(raw.sheets, 2048)
  const ids = new Map<string, string>(), nativeIds = new Set<number>(), targets = new Set<string>()
  const sources: Array<{ sheetId: string; value: Record<string, unknown> }> = []
  let nativeBytes = 0
  for (const entry of raw.sheets) {
    plain(entry, ['id', 'officeSheetId', 'sheetName', 'native', 'baseline', 'unresolved', 'nativeHeaderFooter'])
    if (typeof entry.id !== 'string' || !entry.id.trim() || entry.id.length > 1024 || typeof entry.sheetName !== 'string'
      || typeof entry.officeSheetId !== 'number' || !Number.isSafeInteger(entry.officeSheetId) || entry.officeSheetId <= 0 || entry.officeSheetId > 0xffffffff
      || nativeIds.has(entry.officeSheetId) || ids.has(entry.id)) invalid()
    const matched = workbook.sheets.filter(sheet => sheet.name === entry.sheetName)
    if (matched.length !== 1 || targets.has(matched[0]!.id)) invalid()
    const target = matched[0]!, native = nativeSource(entry.native), baseline = sourceBaseline(entry.baseline)
    list(entry.unresolved, 128)
    if (entry.unresolved.some(code => typeof code !== 'string' || code.length > 256)) invalid()
    nativeBytes += new TextEncoder().encode(JSON.stringify(native)).byteLength
    if (nativeBytes > 32 * 1024 * 1024) invalid()
    nativeIds.add(entry.officeSheetId); targets.add(target.id); ids.set(entry.id, target.id)
    const nativeHeaderFooter = readNativePrintHeader(entry.nativeHeaderFooter, native)
    if (entry.nativeHeaderFooter != null && !nativeHeaderFooter) invalid()
    sources.push({ sheetId: target.id, value: { version: 1, officeSheetId: entry.officeSheetId, sheetName: entry.sheetName, native, baseline, unresolved: [...entry.unresolved],
      ...(nativeHeaderFooter ? { nativeHeaderFooter: cloneModel(nativeHeaderFooter) } : {}) } })
  }
  const settings = rebind(normalizeSheetPrintSettings(raw.settings), ids)
  const retainedAuthors: SheetPrintSettings[] = []
  if (raw.retainedAuthors !== undefined) {
    list(raw.retainedAuthors, 16)
    for (const author of raw.retainedAuthors) retainedAuthors.push(normalizeSheetPrintSettings(author))
  }
  if (new TextEncoder().encode(JSON.stringify({ settings, retainedAuthors })).byteLength > 64 * 1024 * 1024) invalid()
  workbook.printSettings = settings
  for (const source of sources) {
    const sheet = workbook.sheets.find(sheet => sheet.id === source.sheetId)!
    sheet.metadata = { ...sheet.metadata, printOfficeSource: source.value }
  }
  if (retainedAuthors.length) workbook.metadata = { ...workbook.metadata, printOfficeSource: { version: 1, retainedAuthors } }
}
function rebind(settings: SheetPrintSettings, ids: ReadonlyMap<string, string>): SheetPrintSettings {
  const resolve = (id: string): string => ids.get(id) ?? invalid()
  settings.layout.subUnitIds = settings.layout.subUnitIds.map(target => typeof target === 'string' ? resolve(target) : { ...target, id: resolve(target.id) })
  if (settings.sheets) settings.sheets = Object.fromEntries(Object.entries(settings.sheets).map(([id, value]) => [resolve(id), value]))
  return normalizeSheetPrintSettings(settings)
}
