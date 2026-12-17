import type { DocumentModel } from '../../../domain/model'

/** Authored Word compatibility options. Unmapped native flags remain in sourceXml. */
export interface DocumentCompatibility {
  version: 1
  mode?: number
  sourceXml?: string
  noTabHangInd?: boolean
  doNotExpandShiftReturn?: boolean
  adjustLineHeightInTable?: boolean
}

export function normalizeDocumentCompatibility(value: unknown): DocumentCompatibility | undefined {
  if (value === undefined) return undefined
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('文档兼容设置必须为对象。')
  const version = Reflect.get(value, 'version'), mode = Reflect.get(value, 'mode'), sourceXml = Reflect.get(value, 'sourceXml'), noTabHangInd = Reflect.get(value, 'noTabHangInd')
  const doNotExpandShiftReturn = Reflect.get(value, 'doNotExpandShiftReturn')
  const adjustLineHeightInTable = Reflect.get(value, 'adjustLineHeightInTable')
  if (version !== 1 || Object.keys(value).some(key => !['version', 'mode', 'sourceXml', 'noTabHangInd', 'doNotExpandShiftReturn', 'adjustLineHeightInTable'].includes(key))) throw new RangeError('文档兼容设置版本或字段无效。')
  if (mode !== undefined && (typeof mode !== 'number' || !Number.isSafeInteger(mode) || mode < 0 || mode > 0xffff_ffff)) throw new RangeError('文档兼容模式必须为无符号整数。')
  // This bounds the JS source string. The shared Rust XML reader also validates
  // UTF-8 bytes, namespaces, depth, element count and duplicate mode entries.
  if (sourceXml !== undefined && (typeof sourceXml !== 'string' || !sourceXml.length || sourceXml.length > 16 * 1024 * 1024)) throw new RangeError('文档兼容设置来源无效或超过预算。')
  if (noTabHangInd !== undefined && typeof noTabHangInd !== 'boolean') throw new TypeError('文档悬挂缩进制表位兼容设置必须为布尔值。')
  if (doNotExpandShiftReturn !== undefined && typeof doNotExpandShiftReturn !== 'boolean') throw new TypeError('文档手动换行兼容设置必须为布尔值。')
  if (adjustLineHeightInTable !== undefined && typeof adjustLineHeightInTable !== 'boolean') throw new TypeError('表格行网格兼容设置必须为布尔值。')
  return { version: 1, ...(doNotExpandShiftReturn === undefined ? {} : { doNotExpandShiftReturn }),
    ...(adjustLineHeightInTable === undefined ? {} : { adjustLineHeightInTable }), ...(mode === undefined ? {} : { mode }), ...(sourceXml === undefined ? {} : { sourceXml }), ...(noTabHangInd === undefined ? {} : { noTabHangInd }) }
}

/** ONLYOFFICE's absent compatibility setting uses mode 12. */
export function documentCompatibilityMode(model: Pick<DocumentModel, 'metadata'>): number {
  return normalizeDocumentCompatibility(model.metadata?.documentCompatibility)?.mode ?? 12
}

/** Rust supplies the native setting. Existing direct Univer-style metadata is
 * retained for public snapshots; JavaScript does not interpret sourceXml. */
function compatibilityFlag(model: Pick<DocumentModel, 'metadata'>, key: 'noTabHangInd' | 'doNotExpandShiftReturn'): boolean | undefined {
  const native = normalizeDocumentCompatibility(model.metadata?.documentCompatibility)?.[key]
  if (native !== undefined) return native
  const source = model.metadata?.source
  const style = model.metadata?.documentStyle ?? (source && typeof source === 'object' && !Array.isArray(source)
    ? (source as Record<string, unknown>).documentStyle : undefined)
  const flag = style && typeof style === 'object' && !Array.isArray(style)
    ? (style as { compatibilityFlags?: Record<string, unknown> }).compatibilityFlags?.[key] : undefined
  return flag === true || flag === 1 ? true : flag === false || flag === 0 ? false : undefined
}

export function documentNoTabHangIndent(model: Pick<DocumentModel, 'metadata'>): boolean | undefined {
  return compatibilityFlag(model, 'noTabHangInd')
}

export function documentPreservesManualBreakSpacing(model: Pick<DocumentModel, 'metadata'>): boolean {
  return compatibilityFlag(model, 'doNotExpandShiftReturn') === true
}
