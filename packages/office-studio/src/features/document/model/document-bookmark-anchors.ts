import { DOCUMENT_NOTE_KINDS, DocHostKind, documentNotesByKind, isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel, DocumentStoryContent } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from './document-block-host'
import { DOCUMENT_STORY_KEYS, isDocumentTextBoundary } from './document-story'
import { documentDormantNoteDecorationHost, documentDormantNoteDecorations, DOCUMENT_NOTE_DECORATION_HOST_KEYS } from './document-note-decoration-host'
import { assertDocumentNoteReferenceBoundaryRank, type DocumentNoteReferenceOffset } from './document-note-boundary'
import { compareDocumentNoteBoundaries, remapDocumentNoteBoundaryParagraph } from './document-note-boundary-edit'
import { documentNoteEmptyReplacementBoundary, documentNoteInsertionBoundary, type DocumentNoteEmptyReplacementAffinity,
  type DocumentNoteInsertionAffinity } from './document-note-insertion-affinity'

export interface DocumentBookmarkEndpoint { blockId: string; offset: number; noteReferenceCount?: number }
export interface DocumentBookmark {
  id: string; name: string; start: DocumentBookmarkEndpoint; end: DocumentBookmarkEndpoint
  host?: DocumentAuxiliaryBlockHost; hidden?: boolean; metadata?: Record<string, unknown>
}
export interface DocumentBookmarkMetadata { version: 1; bookmarks: DocumentBookmark[] }
export interface DocumentBookmarkParagraph {
  block: { id: string }; text: string; absoluteStart: number; absoluteEnd: number; noteReferences?: readonly DocumentNoteReferenceOffset[]
}
interface DocumentBookmarkMappedBoundary { paragraph: DocumentBookmarkParagraph; offset: number; rank: number }

const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)
const identity = (value: unknown) => typeof value === 'string' && value.length > 0 && value.length <= 256 && value.trim() === value
export const documentBookmarkNameKey = (name: string): string => name.normalize('NFC').toLocaleLowerCase('en-US')

export function assertDocumentBookmarkName(name: unknown, allowHidden = false): asserts name is string {
  if (typeof name !== 'string' || name.length > 40 || !(allowHidden ? /^[\p{L}_][\p{L}\p{N}_]*$/u : /^\p{L}[\p{L}\p{N}_]*$/u).test(name)) {
    throw new TypeError('书签名称须以字母开头，仅包含字母、数字和下划线，且不超过 40 个 UTF-16 单位。')
  }
}
function assertEndpoint(value: unknown): asserts value is DocumentBookmarkEndpoint {
  if (!record(value) || !identity(value.blockId) || !Number.isSafeInteger(value.offset) || Number(value.offset) < 0
    || value.noteReferenceCount !== undefined && (!Number.isSafeInteger(value.noteReferenceCount) || Number(value.noteReferenceCount) < 0)) {
    throw new TypeError('书签段落、UTF-16 位置或注释引用序号无效。')
  }
}
function assertHost(value: unknown): asserts value is DocumentAuxiliaryBlockHost | undefined {
  if (value === undefined) return
  if (!record(value)) throw new TypeError('书签内容区地址无效。')
  if (value.kind === DocHostKind.Story && identity(value.sectionId) && DOCUMENT_STORY_KEYS.includes(value.story as never)) return
  if (value.kind === DocHostKind.Note && isDocumentNoteKind(String(value.noteKind)) && identity(value.noteId)) return
  if (value.kind === DocHostKind.NoteDecoration && isDocumentNoteKind(String(value.noteKind)) && DOCUMENT_NOTE_DECORATION_HOST_KEYS.includes(value.decoration as never)
    && (value.dormantIndex === undefined || Number.isSafeInteger(value.dormantIndex) && Number(value.dormantIndex) >= 0)) return
  throw new TypeError('书签内容区地址无效。')
}

export function assertDocumentBookmarks(value: unknown): asserts value is readonly DocumentBookmark[] {
  if (!Array.isArray(value) || value.length > 100000) throw new TypeError('书签集合须为不超过 100000 项的数组。')
  const ids = new Set<string>(), names = new Map<string, boolean>()
  for (const bookmark of value) {
    if (!record(bookmark) || !identity(bookmark.id) || ids.has(bookmark.id as string)) throw new TypeError('书签身份须非空且不能重复。')
    const metadata = record(bookmark.metadata) ? bookmark.metadata : undefined
    const source = record(metadata?.univerBodyBookmarkSource) ? metadata.univerBodyBookmarkSource : undefined
    const properties = record(source?.properties) ? source.properties : undefined
    const publicName = metadata?.nameContract === 'univer' && source?.rangeType === 3 && source.rangeId === bookmark.id
      && (properties?.bookmarkId ?? source.rangeId) === bookmark.name && identity(bookmark.name)
    const native = record(metadata?.nativeBookmarkSource) ? metadata.nativeBookmarkSource : undefined
    const nativeName = metadata?.nameContract === 'word-native' && native?.version === 1 && identity(native.partName)
      && (identity(native.nativeId) || Number.isSafeInteger(native.nativeId) && Number(native.nativeId) >= 0)
      && native.nativeName === bookmark.name && identity(bookmark.name) && typeof native.startXml === 'string' && typeof native.endXml === 'string'
    const importedName = publicName || nativeName
    if (!importedName) assertDocumentBookmarkName(bookmark.name, true)
    else if (typeof bookmark.name !== 'string') throw new TypeError('公开书签别名无效。')
    assertEndpoint(bookmark.start); assertEndpoint(bookmark.end); assertHost(bookmark.host)
    if (bookmark.hidden !== undefined && bookmark.hidden !== bookmark.name.startsWith('_')) throw new TypeError('隐藏书签状态须与名称的下划线前缀一致。')
    if (bookmark.metadata !== undefined && !record(bookmark.metadata)) throw new TypeError('书签来源信息须为对象。')
    const key = documentBookmarkNameKey(bookmark.name)
    if (names.has(key) && (!importedName || !names.get(key))) throw new TypeError('书签名称不能重复。')
    ids.add(bookmark.id as string); names.set(key, !!importedName)
  }
}

export function documentBookmarkMetadata(metadata?: Record<string, unknown>): readonly DocumentBookmark[] {
  const value = metadata?.officeBookmarks
  if (value === undefined) return []
  if (!record(value) || value.version !== 1) throw new TypeError('书签模型版本无效。')
  assertDocumentBookmarks(value.bookmarks)
  return value.bookmarks
}
export function documentBookmarkMetadataPatch(bookmarks: readonly DocumentBookmark[]): DocumentBookmarkMetadata {
  assertDocumentBookmarks(bookmarks)
  return { version: 1, bookmarks: cloneModel([...bookmarks]) }
}
type DocumentBookmarkOwner = Pick<DocumentModel, 'metadata'> & Partial<Pick<DocumentModel, 'sectionHeaderFooters' | 'footnotes' | 'endnotes' | 'noteSettings'>>

export function setDocumentBookmarks(model: DocumentBookmarkOwner, bookmarks: readonly DocumentBookmark[]): void {
  model.metadata = { ...model.metadata, officeBookmarks: documentBookmarkMetadataPatch(bookmarks) }
  // The root list is authoritative. Stored story metadata is a serialization
  // projection of that list, never a second editable bookmark registry.
  if (model.metadata.documentEditingBlockHost !== undefined) return
  const project = (content: DocumentStoryContent | undefined, host: DocumentAuxiliaryBlockHost) => {
    if (!content) return
    const local = documentBookmarksForHost(bookmarks, host).map(({ host: _host, ...bookmark }) => bookmark)
    if (!local.length && content.metadata?.officeBookmarks === undefined) return
    content.metadata = { ...content.metadata, officeBookmarks: documentBookmarkMetadataPatch(local) }
  }
  for (const [sectionId, section] of Object.entries(model.sectionHeaderFooters ?? {})) {
    for (const [story, content] of Object.entries(section.storyContent ?? {})) {
      project(content, { kind: 'story', sectionId, story: story as typeof DOCUMENT_STORY_KEYS[number] })
    }
  }
  for (const noteKind of DOCUMENT_NOTE_KINDS) {
    for (const [noteId, note] of Object.entries(documentNotesByKind(model, noteKind) ?? {})) {
      project(note.content, { kind: 'note', noteKind, noteId })
    }
    for (const decoration of DOCUMENT_NOTE_DECORATION_HOST_KEYS) project(model.noteSettings?.[noteKind]?.[decoration], { kind: 'noteDecoration', noteKind, decoration })
    for (const [index, content] of documentDormantNoteDecorations(model, noteKind).entries()) project(content, documentDormantNoteDecorationHost(model, noteKind, index))
  }
}
export const documentBookmarksForHost = (bookmarks: readonly DocumentBookmark[], host?: DocumentAuxiliaryBlockHost): DocumentBookmark[] =>
  bookmarks.filter(bookmark => sameDocumentBlockHost(bookmark.host, host)).map(bookmark => cloneModel(bookmark))

/** Imported public bodies own local bookmarks. The snapshot adapter supplies
 * their final host once, before publishing the complete document. */
export function documentBookmarksFromContent(metadata?: Record<string, unknown>, host?: DocumentAuxiliaryBlockHost): DocumentBookmark[] {
  return documentBookmarkMetadata(metadata).map(bookmark => ({ ...cloneModel(bookmark), ...(host ? { host: cloneModel(host) } : { host: undefined }) }))
}
export function mergeDocumentBookmarkHostModel(model: Pick<DocumentModel, 'metadata'>, scoped: Pick<DocumentModel, 'metadata'>, host: DocumentAuxiliaryBlockHost): void {
  if (model.metadata?.officeBookmarks === undefined && scoped.metadata?.officeBookmarks === undefined) return
  const before = documentBookmarkMetadata(model.metadata), after = documentBookmarkMetadata(scoped.metadata)
  setDocumentBookmarks(model, [...before.filter(bookmark => !sameDocumentBlockHost(bookmark.host, host)),
    ...after.filter(bookmark => sameDocumentBlockHost(bookmark.host, host))])
}

function endpointPosition(endpoint: DocumentBookmarkEndpoint, paragraphs: readonly DocumentBookmarkParagraph[]) {
  const paragraph = paragraphs.find(item => item.block.id === endpoint.blockId)
  if (!paragraph || endpoint.offset > paragraph.absoluteEnd - paragraph.absoluteStart || !isDocumentTextBoundary(paragraph.text, endpoint.offset)) {
    throw new RangeError('书签端点未对应到完整的文本段落或 UTF-16 字符。')
  }
  const rank = assertDocumentNoteReferenceBoundaryRank(paragraph.noteReferences ?? [], endpoint.offset, endpoint.noteReferenceCount)
  return { paragraph, offset: paragraph.absoluteStart + endpoint.offset, rank }
}

export function assertDocumentBookmarkParagraphRange(bookmark: DocumentBookmark, paragraphs: readonly DocumentBookmarkParagraph[]): void {
  const start = endpointPosition(bookmark.start, paragraphs), end = endpointPosition(bookmark.end, paragraphs)
  if (compareDocumentNoteBoundaries(start.offset, start.rank, end.offset, end.rank) > 0) throw new RangeError('书签起点不能晚于终点。')
}

/** Prepare against real source and projected destination geometry before any
 * runs change. The field planner supplies empty-reference edit ranks as well. */
export function prepareDocumentBookmarkRangeEdit(bookmarks: readonly DocumentBookmark[], source: readonly DocumentBookmarkParagraph[],
  destination: readonly DocumentBookmarkParagraph[], start: number, end: number, text: string, editRanks?: { start: number; end: number },
  boundaryEdit?: { sourceBlockId: string; insertion?: DocumentNoteInsertionAffinity<DocumentBookmarkMappedBoundary>;
    replacement?: DocumentNoteEmptyReplacementAffinity<DocumentBookmarkMappedBoundary> }): DocumentBookmark[] {
  const sourceIds = new Set(source.map(paragraph => paragraph.block.id))
  const targets = destination.map(paragraph => ({ ...paragraph, id: paragraph.block.id, noteReferences: paragraph.noteReferences ?? [] }))
  const mapOffset = (offset: number, affinity: 'start' | 'end', point: boolean) => {
    if (start === end) return offset < start || offset === start && affinity === 'end' && !point ? offset : offset + text.length
    if (offset < start) return offset
    if (offset >= end) return offset + text.length - (end - start)
    return affinity === 'start' ? start : start + text.length
  }
  return bookmarks.flatMap(bookmark => {
    if (!sourceIds.has(bookmark.start.blockId) && !sourceIds.has(bookmark.end.blockId)) return [cloneModel(bookmark)]
    assertDocumentBookmarkParagraphRange(bookmark, source)
    const from = endpointPosition(bookmark.start, source), to = endpointPosition(bookmark.end, source)
    const point = compareDocumentNoteBoundaries(from.offset, from.rank, to.offset, to.rank) === 0
    if (!point && !text && compareDocumentNoteBoundaries(start, editRanks?.start ?? 0, from.offset, from.rank) <= 0
      && compareDocumentNoteBoundaries(end, editRanks?.end ?? Number.MAX_SAFE_INTEGER, to.offset, to.rank) >= 0) return []
    const remap = (endpoint: DocumentBookmarkEndpoint, sourcePoint: ReturnType<typeof endpointPosition>, affinity: 'start' | 'end') => {
      const offset = mapOffset(sourcePoint.offset, affinity, point)
      const paragraph = targets.find(item => offset >= item.absoluteStart && offset <= item.absoluteEnd)
      if (!paragraph) throw new RangeError('书签编辑后的端点无法映射到段落。')
      const fallback = remapDocumentNoteBoundaryParagraph(sourcePoint.paragraph.noteReferences ?? [], endpoint.offset, endpoint.noteReferenceCount, targets,
        { paragraph, offset: offset - paragraph.absoluteStart })
      const mapped = endpoint.blockId === boundaryEdit?.sourceBlockId
        ? documentNoteEmptyReplacementBoundary(boundaryEdit.replacement, endpoint.offset, sourcePoint.rank, affinity)
          ?? documentNoteInsertionBoundary(boundaryEdit.insertion, endpoint.offset, sourcePoint.rank, affinity, point) ?? fallback : fallback
      const result: DocumentBookmarkEndpoint = { blockId: mapped.paragraph.block.id, offset: mapped.offset,
        ...(mapped.rank === undefined ? {} : { noteReferenceCount: mapped.rank }) }
      return result
    }
    const next = { ...cloneModel(bookmark), start: remap(bookmark.start, from, 'start'), end: remap(bookmark.end, to, 'end') }
    const a = endpointPosition(next.start, destination), b = endpointPosition(next.end, destination)
    if (compareDocumentNoteBoundaries(a.offset, a.rank, b.offset, b.rank) > 0) next.end = { ...next.start }
    assertDocumentBookmarkParagraphRange(next, destination)
    return [next]
  })
}

