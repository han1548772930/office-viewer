import type { DocumentSectionSetup } from '../domain/model'
import { validateDocumentSectionSetupPatch } from '../features/document/services/document-settings'
import { record } from './validation'
import { cloneModel } from '../domain/serialization'

/** Explicit DTO boundary; namespace/XML processing stays in the Rust reader. */
export function normalizeParsedDocumentSectionGeometry(value: unknown): DocumentSectionSetup {
  if (value === undefined || value === null) return {}
  const source = record(value)
  if (source.version !== 1) throw new TypeError('原生文档节几何版本无效。')
  const geometry: DocumentSectionSetup = {}
  for (const key of ['width', 'height', 'marginTop', 'marginRight', 'marginBottom', 'marginLeft', 'columnCount', 'columnGap', 'pageNumberStart'] as const) {
    if (source[key] !== undefined) {
      const number = source[key]
      if (typeof number !== 'number' || !Number.isFinite(number)) throw new TypeError('原生文档节几何尺寸无效。')
      geometry[key] = number
    }
  }
  if (source.orientation !== undefined) {
    if (source.orientation !== 'portrait' && source.orientation !== 'landscape') throw new TypeError('原生文档节页面方向无效。')
    geometry.orientation = source.orientation
  }
  if (source.columnSeparator !== undefined) {
    if (source.columnSeparator !== 'none' && source.columnSeparator !== 'line') throw new TypeError('原生文档节栏分隔无效。')
    geometry.columnSeparator = source.columnSeparator
  }
  if (source.columnProperties !== undefined) {
    if (!Array.isArray(source.columnProperties)) throw new TypeError('原生分节栏定义须为数组。')
    geometry.columnProperties = source.columnProperties.map(value => {
      const column = record(value)
      if (typeof column.width !== 'number' || typeof column.paddingEnd !== 'number') throw new TypeError('原生分节栏尺寸无效。')
      return { width: column.width, paddingEnd: column.paddingEnd }
    })
  }
  if (source.columnSource !== undefined) {
    const native = record(source.columnSource)
    if (native.version !== 1 || typeof native.xml !== 'string') throw new TypeError('原生分节栏来源协议无效。')
    geometry.columnSource = cloneModel({ version: 1, xml: native.xml })
  }
  if (source.sectionStart !== undefined) {
    if (!['nextPage', 'continuous', 'nextColumn', 'evenPage', 'oddPage'].includes(String(source.sectionStart))) throw new TypeError('原生文档分节类型无效。')
    // The physical break belongs to the existing preceding marker mapping.
    // Keep this native field in source provenance; do not reassign it by index.
  }
  if (source.unsupportedFeatures !== undefined && (!Array.isArray(source.unsupportedFeatures)
    || source.unsupportedFeatures.some(feature => typeof feature !== 'string'))) throw new TypeError('原生文档节未映射特征无效。')
  validateDocumentSectionSetupPatch(geometry)
  return geometry
}
