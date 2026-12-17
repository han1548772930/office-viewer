import { DocHostKind, documentNotesByKind } from '../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import type { NativeDocumentBookmarkDto } from './contracts'
import { array, record } from './validation'
import { documentBlockChildContainers } from '../features/document/model/document-structural-blocks'
import { documentBlockHostId, documentStoredBlockHosts, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { documentModelForStoredBlockHost, resolveDocumentStoredBlockHost } from '../features/document/services/document-block-host'
import { assertDocumentBookmarkParagraphRange, documentBookmarkMetadata, documentBookmarkNameKey, setDocumentBookmarks, type DocumentBookmark } from '../features/document/model/document-bookmark-anchors'
import { documentTextFieldParagraphs } from '../features/document/model/document-text-fields'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from '../features/document/model/document-note-boundary'
import { remapDocumentBookmarkReferences } from '../features/document/services/document-bookmark-references'
import { parsedDocumentTextProjection } from './documentTextProjection'
import { copyDocumentBookmarkContent, reserveDocumentBookmarkContentNames } from '../features/document/services/document-bookmark-copy'

interface Address { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost; scoped: DocumentModel; storySource?: Record<string, unknown> }
export interface NativeBookmarkHydration { version: 1; hydratedCount: number; unmapped: Array<{ reason: string; bookmark: NativeDocumentBookmarkDto }> }

function assertDto(value: unknown): asserts value is NativeDocumentBookmarkDto {
  const dto = record(value)
  for (const key of ['id', 'name', 'partName', 'story', 'nativeId', 'nativeName', 'startXml', 'endXml']) {
    const entry = dto[key]
    if (typeof entry !== 'string' || key !== 'startXml' && key !== 'endXml' && (!entry || entry.trim() !== entry)) throw new TypeError('原生书签来源字段无效。')
  }
  if (!/^-?(?:0|[1-9]\d*)$/.test(String(dto.nativeId)) || String(dto.nativeId).length > 128 || String(dto.id).length > 256 || String(dto.name).length > 256) throw new TypeError('原生书签身份无效。')
  if (dto.noteId !== undefined && (typeof dto.noteId !== 'number' || !Number.isSafeInteger(dto.noteId))) throw new TypeError('原生书签注释内容区身份无效。')
  if (dto.metadata !== undefined && (!dto.metadata || typeof dto.metadata !== 'object' || Array.isArray(dto.metadata))) throw new TypeError('原生书签来源属性无效。')
  for (const value of [dto.start, dto.end]) {
    const endpoint = record(value)
    if (typeof endpoint.blockId !== 'string' || !endpoint.blockId || !Number.isSafeInteger(endpoint.offset) || Number(endpoint.offset) < 0
      || !Number.isSafeInteger(endpoint.noteReferenceCount) || Number(endpoint.noteReferenceCount) < 0) throw new RangeError('原生书签 UTF-16 端点或注释引用序号无效。')
  }
}

function sourceAddresses(model: DocumentModel): Map<string, Address[]> {
  const index = new Map<string, Address[]>(), ids = new Set<string>()
  function visit(blocks: readonly DocumentBlock[], scoped: DocumentModel, host?: DocumentAuxiliaryBlockHost, storySource?: Record<string, unknown>): void {
    for (const block of blocks) {
      if (ids.has(block.id)) throw new TypeError('原生书签水合的领域块身份重复。')
      ids.add(block.id)
      const references = [...array(block.metadata.sourceRefs), ...array(record(block.metadata.source).sourceRefs)]
      for (const id of new Set([block.id, record(block.metadata.source).id, ...references.map(value => record(value).nodeId)]
        .filter((value): value is string => typeof value === 'string' && !!value && value.trim() === value))) {
        index.set(id, [...(index.get(id) ?? []), { block, scoped, host, storySource }])
      }
      for (const children of documentBlockChildContainers(block)) visit(children, scoped, host, storySource)
    }
  }
  visit(model.blocks, model)
  for (const { host, blocks } of documentStoredBlockHosts(model)) {
    const content = resolveDocumentStoredBlockHost(model, host).content
    visit(blocks, documentModelForStoredBlockHost(model, host), host, record(content.metadata?.officeStoryBlockSource))
  }
  return index
}

function resolveAddresses(model: DocumentModel, index: Map<string, Address[]>, id: string, dto: NativeDocumentBookmarkDto): Address[] {
  const candidates = (index.get(id) ?? []).filter(candidate => {
    if (dto.story === 'body' && candidate.host) return false
    if (dto.story !== 'body' && !candidate.host) return false
    if (dto.noteId !== undefined) {
      const host = candidate.host
      if (!host || host.kind === DocHostKind.Story || host.noteKind !== dto.story) return false
      if (host.kind === DocHostKind.Note) {
        const note = documentNotesByKind(model, host.noteKind)?.[host.noteId]
        if (host.noteId !== String(dto.noteId) && record(note?.metadata?.officeNoteSource).nativeId !== dto.noteId) return false
      } else {
        const settings = model.noteSettings?.[host.noteKind]
        const content = host.dormantIndex === undefined ? settings?.[host.decoration]
          : array(record(settings?.metadata?.officeDormantNoteDecorations).contents)[host.dormantIndex]
        if (record(record(record(content).metadata).decorationSource).noteId !== dto.noteId) return false
      }
    }
    const references = [...array(candidate.block.metadata.sourceRefs), ...array(record(candidate.block.metadata.source).sourceRefs)]
    return !references.length || references.some(value => { const source = record(value); return source.partName === dto.partName && source.story === dto.story })
  })
  return candidates
}

/** Current marker positions are mapped after all real story/note blocks and
 * their final display projections exist, before native layout-table hydration. */
export function normalizeNativeDocumentBookmarks(model: DocumentModel, values: unknown): NativeBookmarkHydration | undefined {
  if (values === undefined) return undefined
  if (!Array.isArray(values) || values.length > 100_000) throw new RangeError('原生书签数量超过协议预算。')
  const index = sourceAddresses(model), result: NativeBookmarkHydration = { version: 1, hydratedCount: 0, unmapped: [] }
  const bookmarks: DocumentBookmark[] = [], ids = new Set<string>(), nativeNames = new Map<string, string | undefined>()
  const namesByHost = new Map<string, Map<string, string | undefined>>(), claimed = new Set<string>()
  // Reserve the complete original namespace before a shared-part copy is
  // allocated. A later imported original may already own "Name_Copy1".
  for (const value of values) { assertDto(value); claimed.add(value.id); claimed.add(`\u0000office-bookmark-name:${documentBookmarkNameKey(value.name)}`) }
  const registerName = (map: Map<string, string | undefined>, name: string, id: string) => map.set(name, map.has(name) && map.get(name) !== id ? undefined : id)
  let bytes = 0
  for (const value of values) {
    assertDto(value)
    const dto = cloneModel(value)
    if (ids.has(dto.id)) throw new TypeError('原生书签身份重复。')
    ids.add(dto.id); bytes += JSON.stringify(dto).length * 2
    if (bytes > 64 * 1024 * 1024) throw new RangeError('原生书签来源超过归一化内存预算。')
    const starts = resolveAddresses(model, index, dto.start.blockId, dto), ends = resolveAddresses(model, index, dto.end.blockId, dto)
    const pairs = starts.flatMap(first => {
      const matches = ends.filter(last => sameDocumentBlockHost(first.host, last.host))
      return matches.length === 1 && starts.filter(candidate => sameDocumentBlockHost(candidate.host, first.host)).length === 1 ? [{ first, last: matches[0]! }] : []
    })
    const original = pairs.filter(pair => pair.first.storySource?.copiedSharedPart !== true && pair.last.storySource?.copiedSharedPart !== true)
    const provenCopies = pairs.length > 1 && dto.noteId === undefined && dto.story !== 'body' && original.length === 1
      && pairs.every(pair => pair.first.host?.kind === DocHostKind.Story && pair.last.host?.kind === DocHostKind.Story
        && pair.first.storySource?.version === 1 && pair.last.storySource?.version === 1
        && pair.first.storySource?.partName === dto.partName && pair.last.storySource?.partName === dto.partName
        && (pair === original[0] || pair.first.storySource?.copiedSharedPart === true && pair.last.storySource?.copiedSharedPart === true))
    if (!pairs.length || starts.length !== pairs.length || ends.length !== pairs.length || pairs.length > 1 && !provenCopies) {
      result.unmapped.push({ reason: '原生书签两端点未唯一映射到同一真实内容区。', bookmark: dto }); continue
    }
    const primary = provenCopies ? original[0]! : pairs[0]!
    const { first, last } = primary
    const startOffset = parsedDocumentTextProjection(first.block).mapBoundary(dto.start.offset, dto.start.noteReferenceCount)
    const endOffset = parsedDocumentTextProjection(last.block).mapBoundary(dto.end.offset, dto.end.noteReferenceCount)
    if (startOffset === undefined || endOffset === undefined) {
      result.unmapped.push({ reason: '原生书签范围未映射到完整的文字、公式和注释引用边界。', bookmark: dto }); continue
    }
    const currentSource = { version: 1, partName: dto.partName, story: dto.story, ...(dto.noteId === undefined ? {} : { noteId: dto.noteId }),
      nativeId: dto.nativeId, nativeName: dto.nativeName, startXml: dto.startXml, endXml: dto.endXml }
    const metadata = cloneModel(dto.metadata ?? {}), oldProof = record(metadata.nativeBookmarkSource)
    if (dto.name === dto.nativeName) { metadata.nativeBookmarkSource = currentSource; metadata.nameContract = 'word-native' }
    else if (oldProof.version !== 1 || oldProof.nativeName !== dto.name) metadata.nativeBookmarkSource = currentSource
    metadata.nativeBookmarkCurrentSource = currentSource
    const bookmark: DocumentBookmark = { id: dto.id, name: dto.name, hidden: dto.name.startsWith('_'), metadata,
      ...(first.host ? { host: cloneModel(first.host) } : {}),
      start: { blockId: first.block.id, offset: startOffset, noteReferenceCount: assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(first.block.runs), startOffset, dto.start.noteReferenceCount) },
      end: { blockId: last.block.id, offset: endOffset, noteReferenceCount: assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(last.block.runs), endOffset, dto.end.noteReferenceCount) } }
    assertDocumentBookmarkParagraphRange(bookmark, documentTextFieldParagraphs(first.scoped))
    bookmarks.push(bookmark); result.hydratedCount++
    claimed.add(bookmark.id); reserveDocumentBookmarkContentNames({ officeBookmarks: { version: 1, bookmarks: [bookmark] } }, claimed)
    registerName(nativeNames, dto.nativeName, dto.id)
    const registerLocal = (host: DocumentAuxiliaryBlockHost | undefined, id: string) => {
      const key = host ? documentBlockHostId(host) : '', local = namesByHost.get(key) ?? new Map<string, string | undefined>()
      registerName(local, dto.nativeName, id); namesByHost.set(key, local)
    }
    registerLocal(first.host, bookmark.id)
    for (const pair of pairs) {
      if (pair === primary) continue
      const start = parsedDocumentTextProjection(pair.first.block).mapBoundary(dto.start.offset, dto.start.noteReferenceCount)
      const end = parsedDocumentTextProjection(pair.last.block).mapBoundary(dto.end.offset, dto.end.noteReferenceCount)
      if (start === undefined || end === undefined) throw new RangeError('共享原生故事副本的书签端点不再匹配相同的来源文字。')
      const blockMap = new Map([[first.block.id, pair.first.block.id], [last.block.id, pair.last.block.id]])
      const copied = documentBookmarkMetadata(copyDocumentBookmarkContent({ officeBookmarks: { version: 1, bookmarks: [bookmark] } }, [], blockMap, claimed))[0]!
      copied.host = cloneModel(pair.first.host)
      copied.start.offset = start; copied.end.offset = end
      copied.start.noteReferenceCount = assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(pair.first.block.runs), start, dto.start.noteReferenceCount)
      copied.end.noteReferenceCount = assertDocumentNoteReferenceBoundaryRank(documentNoteReferenceOffsets(pair.last.block.runs), end, dto.end.noteReferenceCount)
      copied.metadata = { ...copied.metadata, officeBookmarkSharedPartCopy: { version: 1, sourceId: dto.id, partName: dto.partName } }
      assertDocumentBookmarkParagraphRange(copied, documentTextFieldParagraphs(pair.first.scoped))
      if (bookmarks.length >= 100_000) throw new RangeError('共享原生故事书签副本超过模型预算。')
      bookmarks.push(copied); claimed.add(copied.id); result.hydratedCount++
      registerLocal(pair.first.host, copied.id)
    }
  }
  setDocumentBookmarks(model, bookmarks)
  const remap = (value: string) => nativeNames.get(value)
  remapDocumentBookmarkReferences(model.blocks, remap)
  for (const { host, blocks } of documentStoredBlockHosts(model)) {
    const local = namesByHost.get(documentBlockHostId(host))
    remapDocumentBookmarkReferences(blocks, value => local?.has(value) ? local.get(value) : remap(value))
  }
  return result
}

export function assertHydratedDocumentBookmarks(model: DocumentModel): void {
  for (const bookmark of documentBookmarkMetadata(model.metadata)) {
    const scoped = bookmark.host ? documentModelForStoredBlockHost(model, bookmark.host) : model
    assertDocumentBookmarkParagraphRange(bookmark, documentTextFieldParagraphs(scoped))
  }
}

export function nativeBookmarkRetainedSource(value: unknown): Record<string, unknown>[] {
  if (value === undefined) return []
  const source = record(value)
  if (source.version !== 1 || !Array.isArray(source.unmapped) || source.unmapped.length > 200_000
    || source.unmapped.some(item => !item || typeof item !== 'object' || Array.isArray(item))
    || new TextEncoder().encode(JSON.stringify(source)).byteLength > 16 * 1024 * 1024) {
    throw new TypeError('原生书签保留来源无效或超出预算。')
  }
  return cloneModel(source.unmapped.map(item => record(item)))
}
