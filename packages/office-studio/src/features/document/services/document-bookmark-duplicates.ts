import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBookmarkMetadata, documentBookmarkMetadataPatch, setDocumentBookmarks, type DocumentBookmark } from '../model/document-bookmark-anchors'
import { documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentTextFieldParagraphs, type DocumentTextFieldParagraph } from '../model/document-text-fields'
import { assertDocumentNoteReferenceBoundaryRank } from '../model/document-note-boundary'
import { compareDocumentNoteBoundaries } from '../model/document-note-boundary-edit'
import { copyDocumentBookmarkContent, reserveDocumentBookmarkContentNames } from './document-bookmark-copy'
import { remapDocumentBookmarkReferences } from './document-bookmark-references'
import { visitDocumentBlocks } from '../model/document-structural-blocks'

export interface DocumentBookmarkDuplicateIds {
  block: ReadonlyMap<string, string>
  run: ReadonlyMap<string, string>
  field: ReadonlyMap<string, string>
  bookmark: Map<string, string>
}
export interface DocumentBookmarkInlineCopyRange {
  blockId: string; startOffset: number; endOffset: number
  startNoteReferenceCount?: number; endNoteReferenceCount?: number
  insertionOffset: number; insertionNoteReferenceCount?: number
}

function paragraphOwners(model: DocumentModel): Map<string, { paragraph: DocumentTextFieldParagraph; host?: DocumentAuxiliaryBlockHost }> {
  const owners = new Map<string, { paragraph: DocumentTextFieldParagraph; host?: DocumentAuxiliaryBlockHost }>(), currentHost = documentEditingBlockHost(model)
  const collect = (blocks: DocumentBlock[], host?: DocumentAuxiliaryBlockHost) => {
    for (const paragraph of documentTextFieldParagraphs({ blocks })) {
      if (owners.has(paragraph.block.id)) throw new RangeError('复制书签的文字段落不能由多个内容区持有。')
      owners.set(paragraph.block.id, { paragraph, host })
    }
  }
  collect(model.blocks, currentHost)
  for (const entry of documentStoredBlockHosts(model)) if (!sameDocumentBlockHost(entry.host, currentHost)) collect(entry.blocks, entry.host)
  return owners
}

/** Repeating items own only fully contained bookmarks. Reuse the actual block,
 * run and field maps; a borrowed inline shell never becomes a stored paragraph. */
export function copyDocumentRepeatingContentControlBookmarks(before: DocumentModel, after: DocumentModel,
  ids: DocumentBookmarkDuplicateIds, inline?: DocumentBookmarkInlineCopyRange): void {
  const originals = documentBookmarkMetadata(before.metadata)
  if (!originals.length || !ids.block.size) return
  const existing = documentBookmarkMetadata(after.metadata), existingIds = new Set(existing.map(bookmark => bookmark.id))
  const source = paragraphOwners(before), destination = paragraphOwners(after), scopes = new Map<string, DocumentTextFieldParagraph[]>()
  for (const entry of source.values()) {
    const key = entry.host ? documentBlockHostId(entry.host) : '', list = scopes.get(key) ?? []
    list.push(entry.paragraph); scopes.set(key, list)
  }
  const selected = originals.filter(bookmark => {
    if (!ids.block.has(bookmark.start.blockId) || !ids.block.has(bookmark.end.blockId)
      || existingIds.has(ids.bookmark.get(bookmark.id) ?? '')) return false
    const paragraphs = scopes.get(bookmark.host ? documentBlockHostId(bookmark.host) : '') ?? []
    const first = paragraphs.findIndex(paragraph => paragraph.block.id === bookmark.start.blockId), last = paragraphs.findIndex(paragraph => paragraph.block.id === bookmark.end.blockId)
    if (first < 0 || last < first || paragraphs.slice(first, last + 1).some(paragraph => !ids.block.has(paragraph.block.id))) return false
    if (!inline || bookmark.start.blockId !== inline.blockId && bookmark.end.blockId !== inline.blockId) return true
    if (bookmark.start.blockId !== inline.blockId || bookmark.end.blockId !== inline.blockId) return false
    const references = paragraphs[first]!.noteReferences
    const from = assertDocumentNoteReferenceBoundaryRank(references, bookmark.start.offset, bookmark.start.noteReferenceCount)
    const to = assertDocumentNoteReferenceBoundaryRank(references, bookmark.end.offset, bookmark.end.noteReferenceCount)
    const start = assertDocumentNoteReferenceBoundaryRank(references, inline.startOffset, inline.startNoteReferenceCount)
    const end = assertDocumentNoteReferenceBoundaryRank(references, inline.endOffset, inline.endNoteReferenceCount)
    const point = compareDocumentNoteBoundaries(bookmark.start.offset, from, bookmark.end.offset, to) === 0
    return compareDocumentNoteBoundaries(inline.startOffset, start, bookmark.start.offset, from) <= 0
      && compareDocumentNoteBoundaries(bookmark.end.offset, to, inline.endOffset, end) <= (point ? -1 : 0)
  })
  const claimed = new Set(existing.map(bookmark => bookmark.id))
  reserveDocumentBookmarkContentNames(after.metadata, claimed)
  const metadata = selected.length ? copyDocumentBookmarkContent({ officeBookmarks: documentBookmarkMetadataPatch(selected) }, [], ids.block, claimed, ids.bookmark) : undefined
  const copied = documentBookmarkMetadata(metadata).map(bookmark => {
    const original = selected.find(item => ids.bookmark.get(item.id) === bookmark.id)!
    const start = destination.get(bookmark.start.blockId), end = destination.get(bookmark.end.blockId)
    if (!start || !end || !sameDocumentBlockHost(start.host, end.host)) throw new RangeError('复制书签的端点未对应到同一真实内容区。')
    const result: DocumentBookmark = { ...cloneModel(bookmark), host: start.host ? cloneModel(start.host) : undefined }
    if (inline && original.start.blockId === inline.blockId) {
      const originalParagraph = source.get(inline.blockId)!.paragraph
      const sourceStart = assertDocumentNoteReferenceBoundaryRank(originalParagraph.noteReferences, inline.startOffset, inline.startNoteReferenceCount)
      const prefix = assertDocumentNoteReferenceBoundaryRank(start.paragraph.noteReferences, inline.insertionOffset, inline.insertionNoteReferenceCount)
      for (const edge of ['start', 'end'] as const) {
        const endpoint = original[edge], rank = assertDocumentNoteReferenceBoundaryRank(originalParagraph.noteReferences, endpoint.offset, endpoint.noteReferenceCount)
        result[edge] = { blockId: result[edge].blockId, offset: inline.insertionOffset + endpoint.offset - inline.startOffset,
          noteReferenceCount: prefix + rank - sourceStart }
      }
    }
    return result
  })
  if (copied.length) setDocumentBookmarks(after, [...existing, ...copied])
  const catalog = documentBookmarkMetadata(after.metadata), names = new Map<string, string>()
  for (const original of originals) {
    const copy = catalog.find(bookmark => bookmark.id === ids.bookmark.get(original.id))
    if (copy && !names.has(original.name)) names.set(original.name, copy.name)
  }
  const map = (value: string) => ids.bookmark.get(value) ?? names.get(value)
  const runs = new Set(ids.run.values()), fields = new Set(ids.field.values())
  const copiedBlocks = new Set(ids.block.values())
  const rewrite = (blocks: DocumentBlock[]) => {
    remapDocumentBookmarkReferences(blocks, map, { run: run => runs.has(run.id), field: field => fields.has(field.id) })
    visitDocumentBlocks(blocks, block => {
      if (!copiedBlocks.has(block.id)) return
      const source = block.metadata.univerBodyParagraphSource
      if (!source || typeof source !== 'object' || Array.isArray(source)) return
      for (const value of Array.isArray(Reflect.get(source, 'boundaryTokens')) ? Reflect.get(source, 'boundaryTokens') : []) {
        if (!value || typeof value !== 'object' || Array.isArray(value)) continue
        const previous = Reflect.get(value, 'sourceRangeId')
        if (typeof previous === 'string' && ids.bookmark.has(previous)) Reflect.set(value, 'sourceRangeId', ids.bookmark.get(previous))
      }
    })
  }
  rewrite(after.blocks)
  for (const entry of documentStoredBlockHosts(after)) if (!sameDocumentBlockHost(entry.host, documentEditingBlockHost(after))) rewrite(entry.blocks)
}
