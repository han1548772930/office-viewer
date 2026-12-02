import type { DocumentModel } from '../domain/model'
import type { DocumentWatermarkModel } from '../domain/document-watermark'
import { assertDocumentWatermarkJson, assertDocumentWatermarkSections, normalizeDocumentWatermark } from '../features/document/watermark/document-watermark-model'
import { documentSectionIds, EMPTY_SECTION_HEADER_FOOTER } from '../features/document/services/section-header-footer'
import { sectionStoryLinks } from '../features/document/model/document-section-stories'
import { DOCUMENT_STORY_KEYS } from '../features/document/model/document-story'
import { bindDocumentWatermarkPlacementSource } from '../features/document/watermark/document-watermark-placement'

/** Rust validates these identities against the actual native header/media
 * before returning them. Names alone never identify derived story drawings. */
export interface DocumentWatermarkProjectionIdentity {
  partName: string
  drawingId: string
  relationshipId: string
  nativeSignature: string
  mediaSignature: string
}
export interface DocumentWatermarkImportPayload {
  version: 1
  author?: DocumentWatermarkModel
  sectionIndices?: Record<string, number>
  projections: DocumentWatermarkProjectionIdentity[]
  storyLinks?: Array<{ sectionIndex: number; story: 'header' | 'firstPageHeader' | 'evenPageHeader'; linkedToPrevious: boolean }>
  nativeSource?: DocumentNativeWatermarkSource
}
export interface DocumentNativeWatermarkSource {
  version: 1
  imported: Array<{ ruleId: string; partName: string; drawingId: string; sectionIndex: number; story: 'header' | 'firstPageHeader' | 'evenPageHeader'; kind: 'text' | 'image'; sourceXml: string }>
  retained: Array<{ partName: string; drawingId: string; reason: string; sourceXml: string }>
}
function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('文档水印导入协议无效。')
  return value as Record<string, unknown>
}
function nativePart(value: unknown): string {
  if (typeof value !== 'string' || !value || value.length > 4096) throw new TypeError('文档水印来源部件无效。')
  let decoded: string
  try { decoded = decodeURIComponent(value) } catch { throw new TypeError('文档水印来源部件编码无效。') }
  if (/[\\\u0000-\u001f:#?]/.test(decoded) || decoded.startsWith('/') || decoded.split('/').some(part => part === '..' || part === '.' || !part)) throw new TypeError('文档水印来源部件无效。')
  return value
}
function nativeIdentity(value: unknown, maximum: number, empty = false): string {
  if (typeof value !== 'string' || !empty && !value.trim() || value.length > maximum || /[\u0000-\u001f\u007f]/.test(value)) throw new TypeError('文档原生水印身份无效。')
  return value
}
function projectionKey(partName: string, drawingId: string): string {
  return JSON.stringify([decodeURIComponent(partName).replace(/[A-Z]/g, value => value.toLowerCase()), drawingId])
}
function nativeXml(value: unknown): string {
  if (typeof value !== 'string' || !value.trim() || new TextEncoder().encode(value).byteLength > 1024 * 1024
    || /<!DOCTYPE/i.test(value)) throw new TypeError('文档原生水印 XML 无效或超过来源预算。')
  return value
}
function normalizeNativeSource(value: unknown, author: DocumentWatermarkModel | undefined, sections: Record<string, number> | undefined,
  projections: readonly DocumentWatermarkProjectionIdentity[]): DocumentNativeWatermarkSource {
  const source = record(value)
  if (source.version !== 1 || Object.keys(source).length !== 3 || Object.keys(source).some(key => !['version', 'imported', 'retained'].includes(key))
    || !Array.isArray(source.imported) || source.imported.length > 256 || !Array.isArray(source.retained) || source.retained.length > 4096) throw new TypeError('文档原生水印来源版本或数量无效。')
  const ids = new Set<string>(), rules = new Map(author?.rules.map(rule => [rule.id, rule]) ?? [])
  const native = new Set(projections.map(projection => projectionKey(projection.partName, projection.drawingId)))
  let sourceBytes = 0
  const xml = (value: unknown): string => {
    const result = nativeXml(value)
    sourceBytes += new TextEncoder().encode(result).byteLength
    if (sourceBytes > 16 * 1024 * 1024) throw new RangeError('文档原生水印 XML 聚合超过16MiB来源预算。')
    return result
  }
  const imported = source.imported.map((value): DocumentNativeWatermarkSource['imported'][number] => {
    const raw = record(value)
    if (Object.keys(raw).length !== 7 || Object.keys(raw).some(key => !['ruleId', 'partName', 'drawingId', 'sectionIndex', 'story', 'kind', 'sourceXml'].includes(key))) throw new TypeError('文档原生水印导入关联字段无效。')
    const ruleId = nativeIdentity(raw.ruleId, 512), partName = nativePart(raw.partName), drawingId = nativeIdentity(raw.drawingId, 4096)
    const rule = rules.get(ruleId), sectionIndex = raw.sectionIndex, story = raw.story, kind = raw.kind
    if (ids.has(ruleId) || !rule || rule.scope.kind !== 'section' || !native.has(projectionKey(partName, drawingId))
      || typeof sectionIndex !== 'number' || !Number.isSafeInteger(sectionIndex) || sectionIndex < 0 || sectionIndex >= 40_000 || sections?.[ruleId] !== sectionIndex
      || story !== 'header' && story !== 'firstPageHeader' && story !== 'evenPageHeader' || !rule.headerStories?.includes(story)
      || kind !== 'text' && kind !== 'image' || rule.watermark.type !== kind) throw new TypeError('文档原生水印作者、页眉或投影关联无效。')
    ids.add(ruleId)
    return { ruleId, partName, drawingId, sectionIndex, story, kind, sourceXml: xml(raw.sourceXml) }
  })
  const retained = source.retained.map((value): DocumentNativeWatermarkSource['retained'][number] => {
    const raw = record(value)
    if (Object.keys(raw).length !== 4 || Object.keys(raw).some(key => !['partName', 'drawingId', 'reason', 'sourceXml'].includes(key))) throw new TypeError('文档原生水印保留来源字段无效。')
    return { partName: nativePart(raw.partName), drawingId: nativeIdentity(raw.drawingId, 4096, true), reason: nativeIdentity(raw.reason, 8192), sourceXml: xml(raw.sourceXml) }
  })
  return { version: 1, imported, retained }
}
export function normalizeDocumentWatermarkImport(value: unknown): DocumentWatermarkImportPayload {
  assertDocumentWatermarkJson(value, false, 24 * 1024 * 1024)
  const source = record(value)
  if (source.version !== 1 || Object.keys(source).some(key => !['version', 'author', 'sectionIndices', 'projections', 'storyLinks', 'nativeSource'].includes(key))
    || !Array.isArray(source.projections) || source.projections.length > 4096) throw new TypeError('文档水印导入版本或来源列表无效。')
  const seen = new Set<string>()
  const projections = source.projections.map((value): DocumentWatermarkProjectionIdentity => {
    const raw = record(value)
    if (Object.keys(raw).length !== 5 || Object.keys(raw).some(key => !['partName', 'drawingId', 'relationshipId', 'nativeSignature', 'mediaSignature'].includes(key))
      || [raw.partName, raw.drawingId, raw.relationshipId].some(value => typeof value !== 'string' || !value || value.length > 4096)
      || typeof raw.nativeSignature !== 'string' || !/^[0-9a-f]{16}$/.test(raw.nativeSignature)
      || typeof raw.mediaSignature !== 'string' || !/^[0-9a-f]{16}$/.test(raw.mediaSignature)) throw new TypeError('文档水印原生投影身份无效。')
    const partName = nativePart(raw.partName), drawingId = nativeIdentity(raw.drawingId, 4096), relationshipId = nativeIdentity(raw.relationshipId, 4096)
    const key = projectionKey(partName, drawingId)
    if (seen.has(key)) throw new TypeError('文档水印原生投影身份重复。')
    seen.add(key); return { partName, drawingId, relationshipId, nativeSignature: raw.nativeSignature, mediaSignature: raw.mediaSignature }
  })
  const author = source.author === undefined ? undefined : normalizeDocumentWatermark(source.author)
  let sectionIndices: Record<string, number> | undefined
  if (source.sectionIndices !== undefined) {
    sectionIndices = {}
    const ids = new Set(author?.rules.map(rule => rule.id) ?? [])
    for (const [id, value] of Object.entries(record(source.sectionIndices))) {
      if (!ids.has(id) || typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0 || value >= 40_000) throw new TypeError('文档水印原生节映射无效。')
      Object.defineProperty(sectionIndices, id, { value, enumerable: true, writable: true, configurable: true })
    }
  }
  let storyLinks: DocumentWatermarkImportPayload['storyLinks']
  if (source.storyLinks !== undefined) {
    if (!Array.isArray(source.storyLinks) || source.storyLinks.length > 4096) throw new TypeError('文档水印原生内容区关联无效。')
    const stories = new Set<string>()
    storyLinks = source.storyLinks.map(value => {
      const raw = record(value), sectionIndex = raw.sectionIndex, story = raw.story, linkedToPrevious = raw.linkedToPrevious
      if (Object.keys(raw).length !== 3 || Object.keys(raw).some(key => !['sectionIndex', 'story', 'linkedToPrevious'].includes(key))
        || typeof sectionIndex !== 'number' || !Number.isSafeInteger(sectionIndex) || sectionIndex < 0 || sectionIndex >= 40_000
        || story !== 'header' && story !== 'firstPageHeader' && story !== 'evenPageHeader'
        || typeof linkedToPrevious !== 'boolean' || sectionIndex === 0 && linkedToPrevious) throw new TypeError('文档水印原生内容区关联无效。')
      const key = `${sectionIndex}:${story}`
      if (stories.has(key)) throw new TypeError('文档水印原生内容区关联重复。')
      stories.add(key); return { sectionIndex, story, linkedToPrevious }
    })
  }
  const nativeSource = source.nativeSource === undefined ? undefined : normalizeNativeSource(source.nativeSource, author, sectionIndices, projections)
  return { version: 1, ...(author ? { author } : {}), ...(sectionIndices ? { sectionIndices } : {}), ...(storyLinks ? { storyLinks } : {}), projections,
    ...(nativeSource ? { nativeSource } : {}) }
}
export function applyImportedDocumentWatermark(model: DocumentModel, value: unknown): void {
  const source = normalizeDocumentWatermarkImport(value), sections = documentSectionIds(model), author = source.author
  if (source.storyLinks?.some(link => !sections[link.sectionIndex])) throw new RangeError('文档水印原生内容区不属于当前文档。')
  if (author) {
    for (const rule of author.rules) if (rule.scope.kind === 'section' && source.sectionIndices?.[rule.id] !== undefined) {
      const id = sections[source.sectionIndices[rule.id]!]
      if (!id) throw new RangeError('文档水印原生节不属于当前文档。')
      rule.scope = { kind: 'section', sectionId: id }
    }
    assertDocumentWatermarkSections(author, sections)
  }
  if (author?.rules.length) model.watermark = author
  else delete model.watermark
  for (const link of source.storyLinks ?? []) {
    const id = sections[link.sectionIndex]!, previous = model.sectionHeaderFooters?.[id]
    const section = { ...EMPTY_SECTION_HEADER_FOOTER, ...previous }, links = sectionStoryLinks(section)
    links[link.story] = link.linkedToPrevious
    section.storyLinkToPrevious = links; section.linkToPrevious = DOCUMENT_STORY_KEYS.every(key => links[key])
    model.sectionHeaderFooters = { ...model.sectionHeaderFooters, [id]: section }
  }
  for (const rule of author?.rules ?? []) bindDocumentWatermarkPlacementSource(model, rule)
  if (source.projections.length || source.nativeSource) model.metadata = { ...model.metadata, nativeDocumentWatermarkSource: {
    version: 1, projections: source.projections, ...(source.nativeSource ? { nativeSource: source.nativeSource } : {}),
  } }
}
