import type { SpreadsheetCell, WorkbookModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { documentCustomXmlPartKey, documentCustomXmlUtf8Bytes, isDocumentCustomXmlContentType,
  isDocumentCustomXmlPartName, resolveDocumentCustomXmlTarget } from '../../domain/document-custom-xml.ts'

export interface NativeMetadataRelationship { id: string; kind: string; target: string; external: boolean }
export interface NativeMetadataPackage {
  version: 1
  ownerPart: string
  relationships: NativeMetadataRelationship[]
  parts: Array<{ partName: string; contentType: string; dataBase64: string; relationships?: NativeMetadataRelationship[] }>
}
export interface NativeCellMetadataSource {
  id: string
  xml: string
  package?: NativeMetadataPackage
  workbookPackage?: NativeMetadataPackage
}
export interface NativeCellMetadataCatalog { version: 1; sources: NativeCellMetadataSource[] }
export interface NativeCellMetadataBinding { version: 1; sourceId: string; cellIndex?: number; valueIndex?: number }

const SOURCE_BYTES = 16 * 1024 * 1024, TOTAL_SOURCE_BYTES = 64 * 1024 * 1024, PART_BYTES = 16 * 1024 * 1024
const invalid = (reason: string): never => { throw new TypeError(`CELL_METADATA_INVALID: ${reason}`) }
function object(value: unknown, keys: readonly string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !keys.includes(key))) return invalid('元数据来源字段无效。')
  return value as Record<string, unknown>
}

function relationships(raw: unknown, owner: string): NativeMetadataRelationship[] {
  if (!Array.isArray(raw) || raw.length > 2048) return invalid('元数据关系数量无效。')
  const ids = new Set<string>()
  return raw.map(item => {
    const value = object(item, ['id', 'kind', 'target', 'external'])
    if (typeof value.id !== 'string' || !value.id || value.id.length > 4096 || ids.has(value.id)
      || typeof value.kind !== 'string' || !value.kind || value.kind.length > 4096
      || typeof value.target !== 'string' || !value.target || value.target.length > 32768 || typeof value.external !== 'boolean') return invalid('元数据关系无效或重复。')
    ids.add(value.id)
    if (!value.external) resolveDocumentCustomXmlTarget(owner, value.target)
    return { id: value.id, kind: value.kind, target: value.target, external: value.external }
  })
}

function normalizePackage(raw: unknown): NativeMetadataPackage | undefined {
  if (raw === undefined || raw === null) return undefined
  const value = object(raw, ['version', 'ownerPart', 'relationships', 'parts'])
  if (value.version !== 1 || !isDocumentCustomXmlPartName(value.ownerPart) || !Array.isArray(value.parts) || value.parts.length > 2048) return invalid('元数据依赖闭包无效。')
  const root = relationships(value.relationships, value.ownerPart), names = new Set<string>()
  let bytes = 0
  const parts = value.parts.map(item => {
    const part = object(item, ['partName', 'contentType', 'dataBase64', 'relationships'])
    if (!isDocumentCustomXmlPartName(part.partName) || names.has(documentCustomXmlPartKey(part.partName))
      || !isDocumentCustomXmlContentType(part.contentType) || typeof part.dataBase64 !== 'string'
      || part.dataBase64.length > Math.ceil(PART_BYTES / 3) * 4 || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(part.dataBase64)) return invalid('元数据依赖部件无效。')
    names.add(documentCustomXmlPartKey(part.partName))
    bytes += part.dataBase64.length / 4 * 3 - (part.dataBase64.endsWith('==') ? 2 : part.dataBase64.endsWith('=') ? 1 : 0)
    if (bytes > 64 * 1024 * 1024) return invalid('元数据依赖超过 64 MiB。')
    const edges = part.relationships === undefined ? [] : relationships(part.relationships, part.partName)
    return { partName: part.partName, contentType: part.contentType, dataBase64: part.dataBase64,
      ...(edges.length ? { relationships: edges } : {}) }
  })
  for (const [owner, edges] of [[value.ownerPart, root], ...parts.map(part => [part.partName, part.relationships ?? []] as const)] as const) {
    for (const edge of edges) if (!edge.external && !names.has(documentCustomXmlPartKey(resolveDocumentCustomXmlTarget(owner, edge.target)))) return invalid('元数据依赖部件缺失。')
  }
  return { version: 1, ownerPart: value.ownerPart, relationships: root, parts }
}

/** XML parsing and native index rewriting remain in the Rust IO layer. */
export function normalizeNativeCellMetadataCatalog(raw: unknown): NativeCellMetadataCatalog | undefined {
  if (raw === undefined || raw === null) return undefined
  const value = object(raw, ['version', 'sources'])
  if (value.version !== 1 || !Array.isArray(value.sources) || !value.sources.length || value.sources.length > 64) return invalid('元数据来源表版本或数量无效。')
  const ids = new Set<string>(); let bytes = 0, resourceBytes = 0
  const sources = value.sources.map(item => {
    const source = object(item, ['id', 'xml', 'package', 'workbookPackage'])
    if (typeof source.id !== 'string' || !/^cell-metadata-[0-9a-f]{16}$/.test(source.id) || ids.has(source.id)
      || typeof source.xml !== 'string' || !source.xml.trim() || documentCustomXmlUtf8Bytes(source.xml) > SOURCE_BYTES) return invalid('元数据 XML 或来源标识无效。')
    ids.add(source.id); bytes += documentCustomXmlUtf8Bytes(source.xml)
    if (bytes > TOTAL_SOURCE_BYTES) return invalid('元数据来源 XML 超过 64 MiB。')
    const own = normalizePackage(source.package), workbook = normalizePackage(source.workbookPackage)
    for (const package_ of [own, workbook]) for (const part of package_?.parts ?? []) {
      resourceBytes += part.dataBase64.length / 4 * 3 - (part.dataBase64.endsWith('==') ? 2 : part.dataBase64.endsWith('=') ? 1 : 0)
      if (resourceBytes > 128 * 1024 * 1024) return invalid('元数据来源依赖超过 128 MiB。')
    }
    return { id: source.id, xml: source.xml, ...(own ? { package: own } : {}), ...(workbook ? { workbookPackage: workbook } : {}) }
  })
  return { version: 1, sources }
}

export function normalizeNativeCellMetadataBinding(raw: unknown): NativeCellMetadataBinding | undefined {
  if (raw === undefined || raw === null) return undefined
  const value = object(raw, ['version', 'sourceId', 'cellIndex', 'valueIndex'])
  const index = (index: unknown): index is number => typeof index === 'number' && Number.isSafeInteger(index) && index > 0 && index <= 0xffff_ffff
  if (value.version !== 1 || typeof value.sourceId !== 'string' || !value.sourceId || value.sourceId.length > 128
    || value.cellIndex !== undefined && value.cellIndex !== null && !index(value.cellIndex)
    || value.valueIndex !== undefined && value.valueIndex !== null && !index(value.valueIndex)
    || !index(value.cellIndex) && !index(value.valueIndex)) return invalid('单元格元数据索引无效。')
  return { version: 1, sourceId: value.sourceId, ...(index(value.cellIndex) ? { cellIndex: value.cellIndex } : {}),
    ...(index(value.valueIndex) ? { valueIndex: value.valueIndex } : {}) }
}

/** Only sources still referenced by copied author cells belong in a clipboard payload. */
export function captureNativeCellMetadataCatalog(workbook: WorkbookModel, cells: Iterable<SpreadsheetCell>): NativeCellMetadataCatalog | undefined {
  const ids = new Set<string>()
  for (const cell of cells) {
    const binding = normalizeNativeCellMetadataBinding(cell.metadata?.nativeCellMetadata)
    if (binding) ids.add(binding.sourceId)
  }
  if (!ids.size) return undefined
  const catalog = normalizeNativeCellMetadataCatalog(workbook.metadata?.nativeCellMetadata)
  const sources = catalog?.sources.filter(source => ids.has(source.id)) ?? []
  if (sources.length !== ids.size) return invalid('复制单元格引用的元数据来源缺失。')
  return cloneModel({ version: 1, sources })
}

/** Sources participate in the same candidate/history metadata mutation as the pasted cells. */
export function pasteNativeCellMetadataCatalog(workbook: WorkbookModel, catalog: NativeCellMetadataCatalog | undefined,
  cells: Iterable<SpreadsheetCell>): void {
  const incoming = normalizeNativeCellMetadataCatalog(catalog)
  if (!incoming) return
  const used = new Set<string>()
  for (const cell of cells) {
    const binding = normalizeNativeCellMetadataBinding(cell.metadata?.nativeCellMetadata)
    if (binding) used.add(binding.sourceId)
  }
  const previous = normalizeNativeCellMetadataCatalog(workbook.metadata?.nativeCellMetadata)
  const sources = [...previous?.sources ?? []]
  let changed = false
  for (const source of incoming.sources) {
    if (!used.has(source.id)) continue
    const existing = sources.find(existing => existing.id === source.id)
    if (existing) {
      if (JSON.stringify(existing) !== JSON.stringify(source)) return invalid('同一元数据来源标识对应不同内容。')
    } else { sources.push(cloneModel(source)); changed = true }
  }
  if (changed) workbook.metadata = { ...workbook.metadata, nativeCellMetadata: normalizeNativeCellMetadataCatalog({ version: 1, sources }) }
}
