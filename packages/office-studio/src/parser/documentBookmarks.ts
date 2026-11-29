import type { DocumentBlock, DocumentModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import type { NativeDocumentBookmarkDto } from './contracts'
import { array, record } from './validation'
import { documentBlockChildContainers } from '../features/document/model/document-structural-blocks'
import { documentStoredBlockHosts, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { documentModelForBlockHost } from '../features/document/services/document-block-host'
import { assertDocumentBookmarkParagraphRange, documentBookmarkMetadata, setDocumentBookmarks, type DocumentBookmark } from '../features/document/model/document-bookmark-anchors'
import { documentTextFieldParagraphs } from '../features/document/model/document-text-fields'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from '../features/document/model/document-note-boundary'
import { remapDocumentBookmarkReferences } from '../features/document/services/document-bookmark-references'
import { parsedDocumentTextProjection } from './documentTextProjection'

interface Address { block: DocumentBlock; host?: DocumentAuxiliaryBlockHost; scoped: DocumentModel }
export interface NativeBookmarkHydration { version: 1; hydratedCount: number; unmapped: Array<{ reason: string; bookmark: NativeDocumentBookmarkDto }> }

function assertDto(value: unknown): asserts value is NativeDocumentBookmarkDto {
  const dto = record(value)
  for (const key of ['id', 'name', 'partName', 'story', 'nativeId', 'nativeName', 'startXml', 'endXml']) {
    const entry = dto[key]
    if (typeof entry !== 'string' || key !== 'startXml' && key !== 'endXml' && (!entry || entry.trim() !== entry)) throw new TypeError('原生书签来源字段无效。')
  }
  if (!/^\d+$/.test(String(dto.nativeId)) || Number(dto.nativeId) > Number.MAX_SAFE_INTEGER || String(dto.id).length > 256 || String(dto.name).length > 256) throw new TypeError('原生书签身份无效。')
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
  function visit(blocks: readonly DocumentBlock[], scoped: DocumentModel, host?: DocumentAuxiliaryBlockHost): void {
    for (const block of blocks) {
      if (ids.has(block.id)) throw new TypeError('原生书签水合的领域块身份重复。')
      ids.add(block.id)
      for (const id of new Set([block.id, record(block.metadata.source).id].filter((value): value is string => typeof value === 'string'))) {
        index.set(id, [...(index.get(id) ?? []), { block, scoped, host }])
      }
      for (const children of documentBlockChildContainers(block)) visit(children, scoped, host)
    }
  }
  visit(model.blocks, model)
  for (const { host, blocks } of documentStoredBlockHosts(model)) visit(blocks, documentModelForBlockHost(model, host), host)
  return index
}

function resolveAddress(model: DocumentModel, index: Map<string, Address[]>, id: string, dto: NativeDocumentBookmarkDto): Address | undefined {
  const candidates = (index.get(id) ?? []).filter(candidate => {
    if (dto.story === 'body' && candidate.host) return false
    if (dto.story !== 'body' && !candidate.host) return false
    if (dto.noteId !== undefined) {
      const host = candidate.host
      if (!host || host.kind === 'story' || host.noteKind !== dto.story) return false
      if (host.kind === 'note') {
        const note = (host.noteKind === 'footnote' ? model.footnotes : model.endnotes)?.[host.noteId]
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
  return candidates.length === 1 ? candidates[0] : undefined
}

/** Current marker positions are mapped after all real story/note blocks and
 * their final display projections exist, before native layout-table hydration. */
export function normalizeNativeDocumentBookmarks(model: DocumentModel, values: unknown): NativeBookmarkHydration | undefined {
  if (values === undefined) return undefined
  if (!Array.isArray(values) || values.length > 100_000) throw new RangeError('原生书签数量超过协议预算。')
  const index = sourceAddresses(model), result: NativeBookmarkHydration = { version: 1, hydratedCount: 0, unmapped: [] }
  const bookmarks: DocumentBookmark[] = [], ids = new Set<string>(), nativeNames = new Map<string, string | undefined>()
  let bytes = 0
  for (const value of values) {
    assertDto(value)
    const dto = cloneModel(value)
    if (ids.has(dto.id)) throw new TypeError('原生书签身份重复。')
    ids.add(dto.id); bytes += JSON.stringify(dto).length * 2
    if (bytes > 64 * 1024 * 1024) throw new RangeError('原生书签来源超过归一化内存预算。')
    const first = resolveAddress(model, index, dto.start.blockId, dto), last = resolveAddress(model, index, dto.end.blockId, dto)
    if (!first || !last || !sameDocumentBlockHost(first.host, last.host)) {
      result.unmapped.push({ reason: '原生书签两端点未唯一映射到同一真实内容区。', bookmark: dto }); continue
    }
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
    nativeNames.set(dto.nativeName, nativeNames.has(dto.nativeName) ? undefined : dto.id)
  }
  setDocumentBookmarks(model, bookmarks)
  const remap = (value: string) => nativeNames.get(value)
  remapDocumentBookmarkReferences(model.blocks, remap)
  for (const { blocks } of documentStoredBlockHosts(model)) remapDocumentBookmarkReferences(blocks, remap)
  return result
}

export function assertHydratedDocumentBookmarks(model: DocumentModel): void {
  for (const bookmark of documentBookmarkMetadata(model.metadata)) {
    const scoped = bookmark.host ? documentModelForBlockHost(model, bookmark.host) : model
    assertDocumentBookmarkParagraphRange(bookmark, documentTextFieldParagraphs(scoped))
  }
}
