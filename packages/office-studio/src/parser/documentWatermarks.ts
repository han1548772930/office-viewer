import type { DocumentModel } from '../domain/model'
import type { DocumentWatermarkModel } from '../domain/document-watermark'
import { assertDocumentWatermarkJson, assertDocumentWatermarkSections, normalizeDocumentWatermark } from '../features/document/watermark/document-watermark-model'
import { documentSectionIds, EMPTY_SECTION_HEADER_FOOTER } from '../features/document/services/section-header-footer'
import { sectionStoryLinks } from '../features/document/model/document-section-stories'
import { DOCUMENT_STORY_KEYS } from '../features/document/model/document-story'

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
}
function record(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('文档水印导入协议无效。')
  return value as Record<string, unknown>
}
export function normalizeDocumentWatermarkImport(value: unknown): DocumentWatermarkImportPayload {
  assertDocumentWatermarkJson(value, false, 24 * 1024 * 1024)
  const source = record(value)
  if (source.version !== 1 || Object.keys(source).some(key => !['version', 'author', 'sectionIndices', 'projections', 'storyLinks'].includes(key))
    || !Array.isArray(source.projections) || source.projections.length > 4096) throw new TypeError('文档水印导入版本或来源列表无效。')
  const seen = new Set<string>()
  const projections = source.projections.map((value): DocumentWatermarkProjectionIdentity => {
    const raw = record(value)
    if (Object.keys(raw).length !== 5 || Object.keys(raw).some(key => !['partName', 'drawingId', 'relationshipId', 'nativeSignature', 'mediaSignature'].includes(key))
      || [raw.partName, raw.drawingId, raw.relationshipId].some(value => typeof value !== 'string' || !value || value.length > 4096)
      || typeof raw.nativeSignature !== 'string' || !/^[0-9a-f]{16}$/.test(raw.nativeSignature)
      || typeof raw.mediaSignature !== 'string' || !/^[0-9a-f]{16}$/.test(raw.mediaSignature)) throw new TypeError('文档水印原生投影身份无效。')
    const partName = raw.partName as string, drawingId = raw.drawingId as string, relationshipId = raw.relationshipId as string
    let decoded: string
    try { decoded = decodeURIComponent(partName) } catch { throw new TypeError('文档水印来源部件编码无效。') }
    if (/[\\\u0000-\u001f:#?]/.test(decoded) || decoded.startsWith('/') || decoded.split('/').some(part => part === '..' || part === '.' || !part)) throw new TypeError('文档水印来源部件无效。')
    const key = `${partName}/${drawingId}`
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
  return { version: 1, ...(author ? { author } : {}), ...(sectionIndices ? { sectionIndices } : {}), ...(storyLinks ? { storyLinks } : {}), projections }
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
  if (source.projections.length) model.metadata = { ...model.metadata, nativeDocumentWatermarkSource: { version: 1, projections: source.projections } }
}
