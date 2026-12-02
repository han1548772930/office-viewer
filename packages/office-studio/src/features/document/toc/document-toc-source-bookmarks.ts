import type { DocumentModel } from '../../../domain/model'
import { documentId, runText, sliceRuns } from '../model/document-model'
import { documentBookmarkMetadata, documentBookmarkNameKey, setDocumentBookmarks, type DocumentBookmark } from '../model/document-bookmark-anchors'
import { documentTextFieldParagraphs, documentTextFields, setDocumentTextFields } from '../model/document-text-fields'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentTocBlocks, type DocumentTocMetadata } from './document-toc'
import { documentTocPageReference, documentTocPageResultField } from './document-toc-instructions'

const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const nativeName = (value: string) => value.length <= 40 && /^[\p{L}_][\p{L}\p{N}_]*$/u.test(value)
const quote = (value: string) => `"${value.replaceAll('\\', '\\\\').replaceAll('"', '\\"')}"`
function generatedName(id: string): string {
  let hash = 2166136261
  for (let index = 0; index < id.length; index++) hash = Math.imul(hash ^ id.charCodeAt(index), 16777619)
  return `_Toc_${(hash >>> 0).toString(36)}`
}

/** A PAGEREF target must be a real stored bookmark when the file is opened in
 * Office. Prepare that source anchor with the result, not as an export-only
 * alias. TC identity and offset stay independent from the paragraph identity. */
export function ensureDocumentTocSourceBookmarks(model: DocumentModel, tocId?: string): void {
  const entries = documentTocBlocks(model, tocId).filter(block => (block.metadata.documentToc as DocumentTocMetadata).role === 'entry')
  if (!entries.length) return
  const paragraphs = new Map(documentTextFieldParagraphs(model).map(paragraph => [paragraph.block.id, paragraph])), bookmarks = [...documentBookmarkMetadata(model.metadata)]
  let bookmarksChanged = false
  for (const block of entries) {
    const metadata = block.metadata.documentToc as DocumentTocMetadata
    if (!metadata.headingId) continue
    const paragraphId = metadata.headingParagraphId ?? metadata.headingId, paragraph = paragraphs.get(paragraphId), offset = metadata.headingOffset ?? 0
    if (!paragraph || !isDocumentTextBoundary(paragraph.text, offset)) throw new RangeError('目录源书签没有对应到真实正文的 UTF-16 位置。')
    const fields = documentTextFields(block), page = fields.find(documentTocPageResultField), reference = page && documentTocPageReference(page)
    let name = metadata.headingBookmark ?? reference?.target ?? metadata.headingId
    const matches = () => bookmarks.filter(bookmark => documentBookmarkNameKey(bookmark.name) === documentBookmarkNameKey(name))
    const sameSource = (bookmark: DocumentBookmark) => !bookmark.host && bookmark.start.blockId === paragraphId && bookmark.start.offset === offset
    let matched = matches()
    if (!nativeName(name) || matched.length > 1 || matched.length === 1 && !sameSource(matched[0]!)) {
      const base = generatedName(metadata.headingId); name = base
      for (let suffix = 1; matches().length > 1 || matches().some(bookmark => !sameSource(bookmark)); suffix++) name = `${base}_${suffix}`
      matched = matches()
    }
    if (!matched.length) {
      const source = { version: 1, sourceId: metadata.headingId, ...(metadata.sourceFieldId ? { sourceFieldId: metadata.sourceFieldId } : {}), owners: [metadata.id] }
      bookmarks.push({ id: documentId('bookmark'), name, start: { blockId: paragraphId, offset }, end: { blockId: paragraphId, offset },
        hidden: name.startsWith('_'), metadata: { documentTocSource: source } })
      bookmarksChanged = true
    } else {
      const bookmark = matched[0]!, source = record(bookmark.metadata?.documentTocSource)
      if (source.version === 1 && Array.isArray(source.owners) && !source.owners.includes(metadata.id)) {
        const index = bookmarks.indexOf(bookmark)
        bookmarks[index] = { ...bookmark, metadata: { ...bookmark.metadata, documentTocSource: { ...source, owners: [...source.owners, metadata.id] } } }
        bookmarksChanged = true
      }
    }
    if (metadata.headingBookmark !== name) block.metadata.documentToc = { ...metadata, headingBookmark: name }
    if (page && reference?.target !== name) setDocumentTextFields(block, fields.map(field => field.id === page.id ? { ...field,
      instruction: field.instruction?.replace(/^(\s*PAGEREF\s+)(?:"(?:\\.|[^"\\])*"|[^\s\\]+)/i, (_match, prefix: string) => prefix + quote(name)) ?? `PAGEREF ${quote(name)} \\h` } : field))
    if (metadata.native?.hyperlinks === false) continue
    const prefixEnd = Math.min(metadata.headingText?.length ?? page?.startOffset ?? runText(block.runs).length, runText(block.runs).length)
    const prefix = sliceRuns(block.runs, 0, prefixEnd), suffix = sliceRuns(block.runs, prefixEnd)
    block.runs = [...prefix.map(run => ({ ...run, metadata: { ...run.metadata, link: `#${name}` } })), ...suffix]
    delete block.metadata.html
  }
  if (bookmarksChanged) setDocumentBookmarks(model, bookmarks)
}
