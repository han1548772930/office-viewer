import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost } from '../model/document-block-host'
import { documentBookmarkMetadata, setDocumentBookmarks } from '../model/document-bookmark-anchors'
import { documentTextFieldParagraphs } from '../model/document-text-fields'

/** Structural row/container edits retain IDs. Removed endpoints contract to
 * surviving text within their original range; deleting the whole item removes
 * its bookmark. Foreign hosts are never inferred from the current body. */
export function reconcileDocumentBookmarkStructures(before: DocumentModel, after: DocumentModel): void {
  const bookmarks = documentBookmarkMetadata(after.metadata)
  if (!bookmarks.length) return
  const currentHost = documentEditingBlockHost(after)
  const sourceHosts = new Map<string, ReturnType<typeof documentTextFieldParagraphs>>()
  const targetHosts = new Map<string, ReturnType<typeof documentTextFieldParagraphs>>()
  const collect = (model: DocumentModel, output: typeof sourceHosts) => {
    if (currentHost) output.set(documentBlockHostId(currentHost), documentTextFieldParagraphs(model))
    else {
      output.set('', documentTextFieldParagraphs(model))
      for (const entry of documentStoredBlockHosts(model)) output.set(documentBlockHostId(entry.host), documentTextFieldParagraphs({ blocks: entry.blocks }))
    }
  }
  collect(before, sourceHosts); collect(after, targetHosts)
  const next = bookmarks.flatMap(bookmark => {
    if (currentHost && !sameDocumentBlockHost(bookmark.host, currentHost)) return [cloneModel(bookmark)]
    const key = bookmark.host ? documentBlockHostId(bookmark.host) : '', source = sourceHosts.get(key), destination = targetHosts.get(key)
    if (!destination) return []
    if (destination.some(paragraph => paragraph.block.id === bookmark.start.blockId) && destination.some(paragraph => paragraph.block.id === bookmark.end.blockId)) return [cloneModel(bookmark)]
    if (!source) throw new RangeError('结构编辑后的新书签端点不存在。')
    const first = source.findIndex(paragraph => paragraph.block.id === bookmark.start.blockId), last = source.findIndex(paragraph => paragraph.block.id === bookmark.end.blockId)
    if (first < 0 || last < first) throw new RangeError('结构编辑的书签源范围无效。')
    const surviving = source.slice(first, last + 1).map(paragraph => destination.find(target => target.block.id === paragraph.block.id)).filter((paragraph): paragraph is NonNullable<typeof paragraph> => !!paragraph)
      .sort((a, b) => a.absoluteStart - b.absoluteStart)
    if (!surviving.length) return []
    const start = surviving[0]!, end = surviving.at(-1)!
    return [{ ...cloneModel(bookmark), start: start.block.id === bookmark.start.blockId ? { ...bookmark.start } : { blockId: start.block.id, offset: 0 },
      end: end.block.id === bookmark.end.blockId ? { ...bookmark.end } : { blockId: end.block.id, offset: end.text.length } }]
  })
  if (JSON.stringify(next) !== JSON.stringify(bookmarks)) setDocumentBookmarks(after, next)
}
