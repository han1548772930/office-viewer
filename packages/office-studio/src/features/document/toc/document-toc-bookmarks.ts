import type { DocumentModel } from '../../../domain/model'
import type { DocumentCommentParagraphEdit } from '../comments/document-comment-anchors'
import { assertDocumentBookmarkParagraphRange, documentBookmarkMetadata, setDocumentBookmarks, type DocumentBookmarkEndpoint } from '../model/document-bookmark-anchors'
import { remapDocumentNoteBoundaryParagraph } from '../model/document-note-boundary-edit'
import { isDocumentTextBoundary } from '../model/document-story'
import type { DocumentTextFieldParagraph } from '../model/document-text-fields'

/** Generated heading and page edits retain surviving bookmark IDs and native note affinities. */
export function transformDocumentTocBookmarks(model: DocumentModel, source: readonly DocumentTextFieldParagraph[],
  destination: readonly DocumentTextFieldParagraph[], edits: ReadonlyMap<string, readonly DocumentCommentParagraphEdit[]>): void {
  const bookmarks = documentBookmarkMetadata(model.metadata)
  if (!bookmarks.length) return
  const targets = destination.map(paragraph => ({ ...paragraph, id: paragraph.block.id }))
  const byId = new Map(targets.map(paragraph => [paragraph.id, paragraph]))
  const sourceIds = new Set(source.map(paragraph => paragraph.block.id))
  const next = bookmarks.flatMap(bookmark => {
    if (bookmark.host) return [bookmark]
    const generated = bookmark.metadata?.documentTocSource
    if (!sourceIds.has(bookmark.start.blockId) && bookmark.start.blockId === bookmark.end.blockId
      && bookmark.start.offset === bookmark.end.offset && bookmark.start.noteReferenceCount === bookmark.end.noteReferenceCount
      && generated && typeof generated === 'object' && !Array.isArray(generated)) {
      const provenance = generated as Record<string, unknown>
      if (provenance.version === 1 && typeof provenance.sourceId === 'string' && provenance.sourceId
        && Array.isArray(provenance.owners) && provenance.owners.length && provenance.owners.every(id => typeof id === 'string' && id)
        && (provenance.sourceId === bookmark.start.blockId || typeof provenance.sourceFieldId === 'string' && provenance.sourceFieldId)) return []
    }
    assertDocumentBookmarkParagraphRange(bookmark, source)
    const first = source.findIndex(paragraph => paragraph.block.id === bookmark.start.blockId)
    const last = source.findIndex(paragraph => paragraph.block.id === bookmark.end.blockId)
    const survivors = source.slice(first, last + 1).flatMap(paragraph => {
      const target = byId.get(paragraph.block.id)
      return target ? [target] : []
    })
    if (!survivors.length) return []
    const point = bookmark.start.blockId === bookmark.end.blockId && bookmark.start.offset === bookmark.end.offset
      && bookmark.start.noteReferenceCount === bookmark.end.noteReferenceCount
    const endpoint = (value: DocumentBookmarkEndpoint, affinity: 'start' | 'end'): DocumentBookmarkEndpoint => {
      const target = byId.get(value.blockId)
      if (!target) {
        const edge = affinity === 'start' ? survivors[0]! : survivors.at(-1)!
        return { blockId: edge.id, offset: affinity === 'start' ? 0 : edge.text.length }
      }
      let offset = value.offset
      for (const edit of edits.get(value.blockId) ?? []) {
        if (edit.startOffset === edit.endOffset) {
          if (offset > edit.startOffset || offset === edit.startOffset && (affinity === 'start' || point)) offset += edit.insertedText.length
        } else if (offset >= edit.endOffset) offset += edit.insertedText.length - (edit.endOffset - edit.startOffset)
        else if (offset > edit.startOffset) offset = edit.startOffset + (affinity === 'end' ? edit.insertedText.length : 0)
      }
      if (!isDocumentTextBoundary(target.text, offset)) offset += affinity === 'start' ? -1 : 1
      const previous = source.find(paragraph => paragraph.block.id === value.blockId)!
      const mapped = remapDocumentNoteBoundaryParagraph(previous.noteReferences, value.offset, value.noteReferenceCount, targets, { paragraph: target, offset })
      return { blockId: mapped.paragraph.id, offset: mapped.offset, ...(mapped.rank === undefined ? {} : { noteReferenceCount: mapped.rank }) }
    }
    const value = { ...bookmark, start: endpoint(bookmark.start, 'start'), end: endpoint(bookmark.end, 'end') }
    assertDocumentBookmarkParagraphRange(value, destination)
    return [value]
  })
  if (JSON.stringify(next) !== JSON.stringify(bookmarks)) setDocumentBookmarks(model, next)
}
