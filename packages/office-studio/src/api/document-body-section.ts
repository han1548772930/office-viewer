import type { DocumentSectionBreakType, DocumentSectionSetup } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { validateDocumentSectionSetupPatch } from '../features/document/services/document-settings'
import { bodyBoolean, bodyNumber, bodyRecord, type UniverBodyRecord } from './document-body-style'
import { documentBodyArray } from './document-body-types'

/** Cell LF tokens terminate cell subdocuments. They never introduce a body
 * section or inherit a neighboring section's header/footer configuration. */
export function documentBodyTopLevelSections(body: UniverBodyRecord): UniverBodyRecord[] {
  const tables = documentBodyArray(body.tables, 'tables').map(table => {
    const start = table.startIndex, end = table.endIndex
    if (typeof start !== 'number' || typeof end !== 'number' || !Number.isSafeInteger(start) || !Number.isSafeInteger(end)
      || start < 0 || end <= start) throw new RangeError('表格的公开半开范围无效。')
    return { start, end }
  }).sort((a, b) => a.start - b.start || b.end - a.end)
  const outer: typeof tables = []
  for (const table of tables) {
    const previous = outer.at(-1)
    if (!previous || table.start >= previous.end) outer.push(table)
    else if (table.end > previous.end) throw new RangeError('公开表格范围只能嵌套或独立，不能交叉。')
  }
  return documentBodyArray(body.sectionBreaks, 'sectionBreaks').filter(section => {
    const offset = section.startIndex
    if (typeof offset !== 'number' || !Number.isSafeInteger(offset) || offset < 0) throw new RangeError('公开分节偏移无效。')
    let low = 0, high = outer.length
    while (low < high) { const mid = (low + high) >>> 1; if (outer[mid]!.start < offset) low = mid + 1; else high = mid }
    return !low || offset >= outer[low - 1]!.end
  })
}

// The public descriptor terminates its section; sectionType describes that
// section's beginning. A local sectionBreak block introduces the next section.
export const DOCUMENT_BODY_SECTION_TYPES: readonly DocumentSectionBreakType[] = [
  'unspecified', 'continuous', 'nextColumn', 'nextPage', 'evenPage', 'oddPage',
]

export function documentSectionTypeFromBody(value: unknown): DocumentSectionBreakType {
  const type = bodyNumber(value) ?? 0
  if (!Number.isSafeInteger(type) || !DOCUMENT_BODY_SECTION_TYPES[type]) throw new RangeError('文档分节类型无效。')
  return DOCUMENT_BODY_SECTION_TYPES[type]!
}

export type DocumentSectionGridType = 0 | 1 | 2 | 3

export function assertDocumentSectionGridType(value: unknown): asserts value is DocumentSectionGridType {
  if (value !== 0 && value !== 1 && value !== 2 && value !== 3) throw new RangeError('节网格类型必须为 0、1、2 或 3。')
}

/** Public page/column geometry is already expressed in 96-DPI pixels. */
export function documentSectionSetupFromBody(value: unknown): DocumentSectionSetup {
  const raw = bodyRecord(value), result: DocumentSectionSetup = {}, size = bodyRecord(raw.pageSize)
  if (raw.gridType !== undefined) assertDocumentSectionGridType(raw.gridType)
  for (const key of ['charSpace', 'linePitch'] as const) {
    const size = raw[key]
    if (size === undefined) continue
    const units = key === 'charSpace' ? 3072 : 15
    if (typeof size !== 'number' || !Number.isFinite(size) || size * units < -2147483648 || size * units > 2147483647)
      throw new RangeError('节网格尺寸超出原生整数范围。')
  }
  const native = bodyRecord(raw.officeStudio).nativeGridType
  if (native !== undefined) assertDocumentSectionGridType(native)
  for (const key of ['width', 'height'] as const) {
    const current = bodyNumber(size[key]); if (current !== undefined) result[key] = current
  }
  for (const key of ['marginTop', 'marginRight', 'marginBottom', 'marginLeft', 'marginHeader', 'marginFooter', 'pageNumberStart'] as const) {
    const current = bodyNumber(raw[key]); if (current !== undefined) result[key] = current
  }
  if (raw.pageOrient !== undefined && raw.pageOrient !== null) {
    if (raw.pageOrient !== 0 && raw.pageOrient !== 1) throw new RangeError('文档页面方向无效。')
    result.orientation = raw.pageOrient === 1 ? 'landscape' : 'portrait'
  }
  if (raw.sectionType !== undefined) result.sectionStart = documentSectionTypeFromBody(raw.sectionType)
  if (raw.columnProperties !== undefined) {
    const columns = documentBodyArray(raw.columnProperties, '分节栏定义')
    if (!columns.length) throw new RangeError('分节栏定义不能为空。')
    for (const column of columns) {
      const width = bodyNumber(column.width), gap = bodyNumber(column.paddingEnd)
      if (width === undefined || width <= 0 || gap === undefined || gap < 0) throw new RangeError('分节栏宽和间距无效。')
    }
    result.columnCount = columns.length
    result.columnGap = Number(columns[0]!.paddingEnd)
    if (bodyRecord(raw.officeStudio).sectionColumnsMode !== 'equal') result.columnProperties = columns.map(column => ({ width: Number(column.width), paddingEnd: Number(column.paddingEnd) }))
  }
  if (bodyRecord(raw.officeStudio).sectionColumnSource !== undefined) result.columnSource = cloneModel(bodyRecord(raw.officeStudio).sectionColumnSource) as DocumentSectionSetup['columnSource']
  if (raw.columnSeparatorType !== undefined && raw.columnSeparatorType !== null) {
    if (![0, 1, 2].includes(Number(raw.columnSeparatorType)) || typeof raw.columnSeparatorType !== 'number') throw new RangeError('分节栏分隔线无效。')
    result.columnSeparator = raw.columnSeparatorType === 2 ? 'line' : 'none'
  }
  if (raw.noteProperties !== undefined) result.noteProperties = cloneModel(bodyRecord(raw.noteProperties)) as DocumentSectionSetup['noteProperties']
  const suppress = bodyBoolean(raw.suppressEndnotes)
  if (suppress !== undefined) result.suppressEndnotes = suppress
  validateDocumentSectionSetupPatch(result)
  return result
}

export function documentSectionSetupToBody(setup: DocumentSectionSetup | undefined, source: unknown): UniverBodyRecord {
  const raw = cloneModel(bodyRecord(source))
  if (!setup) return raw
  validateDocumentSectionSetupPatch(setup)
  const size = bodyRecord(raw.pageSize)
  if (setup.width !== undefined || setup.height !== undefined) raw.pageSize = { ...size,
    ...(setup.width === undefined ? {} : { width: setup.width }), ...(setup.height === undefined ? {} : { height: setup.height }) }
  for (const key of ['marginTop', 'marginRight', 'marginBottom', 'marginLeft', 'marginHeader', 'marginFooter', 'pageNumberStart', 'noteProperties', 'suppressEndnotes'] as const) {
    if (setup[key] !== undefined) raw[key] = cloneModel(setup[key])
  }
  if (setup.orientation !== undefined) raw.pageOrient = setup.orientation === 'landscape' ? 1 : 0
  if (setup.sectionStart !== undefined) raw.sectionType = DOCUMENT_BODY_SECTION_TYPES.indexOf(setup.sectionStart)
  if (setup.columnSeparator !== undefined) raw.columnSeparatorType = setup.columnSeparator === 'line' ? 2 : 1
  if (setup.columnProperties) {
    const prior = documentBodyArray(raw.columnProperties, '分节栏定义')
    raw.columnProperties = setup.columnProperties.map((column, index) => ({ ...prior[index], ...column }))
    raw.officeStudio = { ...bodyRecord(raw.officeStudio), sectionColumnsMode: 'explicit' }
  } else if (setup.columnCount !== undefined) {
    const prior = documentBodyArray(raw.columnProperties, '分节栏定义'), gap = setup.columnGap ?? 18, count = setup.columnCount
    const width = setup.width ?? Number(size.width), left = setup.marginLeft ?? Number(raw.marginLeft ?? 0), right = setup.marginRight ?? Number(raw.marginRight ?? 0)
    const available = width - left - right - gap * (count - 1)
    if (Number.isFinite(available) && available <= 0) throw new RangeError('分节栏没有可用内容宽度。')
    if (Number.isFinite(available)) raw.columnProperties = Array.from({ length: count }, (_, index) => ({
      ...prior[index], width: available / count, paddingEnd: index + 1 === count ? 0 : gap,
    }))
    raw.officeStudio = { ...bodyRecord(raw.officeStudio), sectionColumnsMode: 'equal' }
  }
  if (setup.columnSource) raw.officeStudio = { ...bodyRecord(raw.officeStudio), sectionColumnSource: cloneModel(setup.columnSource) }
  return raw
}
