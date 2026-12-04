import type { DocumentModel } from '../../../domain/model'

/** Authored Word compatibility options. Other native flags remain in sourceXml. */
export interface DocumentCompatibility {
  version: 1
  mode?: number
  sourceXml?: string
}

export function normalizeDocumentCompatibility(value: unknown): DocumentCompatibility | undefined {
  if (value === undefined) return undefined
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('文档兼容设置必须为对象。')
  const version = Reflect.get(value, 'version'), mode = Reflect.get(value, 'mode'), sourceXml = Reflect.get(value, 'sourceXml')
  if (version !== 1 || Object.keys(value).some(key => !['version', 'mode', 'sourceXml'].includes(key))) throw new RangeError('文档兼容设置版本或字段无效。')
  if (mode !== undefined && (typeof mode !== 'number' || !Number.isSafeInteger(mode) || mode < 0 || mode > 0xffff_ffff)) throw new RangeError('文档兼容模式必须为无符号整数。')
  // This bounds the JS source string. The shared Rust XML reader also validates
  // UTF-8 bytes, namespaces, depth, element count and duplicate mode entries.
  if (sourceXml !== undefined && (typeof sourceXml !== 'string' || !sourceXml.length || sourceXml.length > 16 * 1024 * 1024)) throw new RangeError('文档兼容设置来源无效或超过预算。')
  return { version: 1, ...(mode === undefined ? {} : { mode }), ...(sourceXml === undefined ? {} : { sourceXml }) }
}

/** ONLYOFFICE's absent compatibility setting uses mode 12. */
export function documentCompatibilityMode(model: Pick<DocumentModel, 'metadata'>): number {
  return normalizeDocumentCompatibility(model.metadata?.documentCompatibility)?.mode ?? 12
}
