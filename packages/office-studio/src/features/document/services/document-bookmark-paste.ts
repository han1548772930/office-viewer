import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBookmarkMetadata, documentBookmarkMetadataPatch, assertDocumentBookmarkParagraphRange, setDocumentBookmarks, type DocumentBookmark } from '../model/document-bookmark-anchors'
import { documentEditingBlockHost } from '../model/document-block-host'
import { documentTextFieldParagraphs } from '../model/document-text-fields'
import { documentNoteReferenceOffsets, remapDocumentNoteReferenceBoundary } from '../model/document-note-boundary'
import { copyDocumentBookmarkContent, reserveDocumentBookmarkContentNames } from './document-bookmark-copy'

export function prepareDocumentClipboardBookmarks(sourceBlocks: readonly DocumentBlock[], copies: DocumentBlock[], blockIds: ReadonlyMap<string, string>,
  destination?: Pick<DocumentModel, 'metadata'>): void {
  const payloads = sourceBlocks.map(block => block.metadata.documentClipboardBookmarks).filter(value => value !== undefined)
  if (payloads.length > 1) throw new TypeError('复制书签来源重复。')
  if (!payloads.length) return
  const metadata = { officeBookmarks: payloads[0] }, claimed = new Set(documentBookmarkMetadata(destination?.metadata).map(bookmark => bookmark.id))
  reserveDocumentBookmarkContentNames(destination?.metadata, claimed)
  const copied = copyDocumentBookmarkContent(metadata, copies, blockIds, claimed), bookmarks = documentBookmarkMetadata(copied)
  if (bookmarks.length && copies[0]) copies[0].metadata.documentPasteBookmarks = documentBookmarkMetadataPatch(bookmarks)
}

export function takeDocumentPasteBookmarks(blocks: readonly DocumentBlock[]): DocumentBookmark[] {
  const result: DocumentBookmark[] = []
  for (const block of blocks) {
    if (block.metadata.documentPasteBookmarks === undefined) continue
    result.push(...documentBookmarkMetadata({ officeBookmarks: block.metadata.documentPasteBookmarks }).map(bookmark => cloneModel(bookmark)))
    delete block.metadata.documentPasteBookmarks
  }
  return result
}

/** Publish only after the copied blocks/runs have their real destination. */
export function publishDocumentPasteBookmarks(model: DocumentModel, bookmarks: readonly DocumentBookmark[],
  inline?: { source: DocumentBlock; blockId: string; offset: number }): void {
  if (!bookmarks.length) return
  const paragraphs = documentTextFieldParagraphs(model), host = documentEditingBlockHost(model)
  const sourceReferences = inline ? documentNoteReferenceOffsets(inline.source.runs) : undefined
  const destination = inline ? paragraphs.find(paragraph => paragraph.block.id === inline.blockId) : undefined
  if (inline && !destination) throw new RangeError('粘贴书签的真实文字段落已不存在。')
  const copied = bookmarks.map(bookmark => {
    const result: DocumentBookmark = { ...cloneModel(bookmark), host: host ? cloneModel(host) : undefined }
    if (inline) for (const edge of ['start', 'end'] as const) {
      if (bookmark[edge].blockId !== inline.source.id) throw new RangeError('行内粘贴书签超出复制段落。')
      const mapped = remapDocumentNoteReferenceBoundary(sourceReferences!, destination!.noteReferences, bookmark[edge].offset,
        inline.offset + bookmark[edge].offset, bookmark[edge].noteReferenceCount)
      result[edge] = { blockId: inline.blockId, offset: mapped.offset, ...(mapped.rank === undefined ? {} : { noteReferenceCount: mapped.rank }) }
    }
    assertDocumentBookmarkParagraphRange(result, paragraphs)
    return result
  })
  setDocumentBookmarks(model, [...documentBookmarkMetadata(model.metadata), ...copied])
}
