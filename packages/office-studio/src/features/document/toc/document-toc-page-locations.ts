import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout } from '../layout/document-layout-types'
import { documentTextFieldParagraphs, documentTextFieldRanges } from '../model/document-text-fields'
import { documentBookmarkMetadata, documentBookmarkNameKey } from '../model/document-bookmark-anchors'
import type { DocumentTocPageLocation, DocumentTocPageLocations } from './document-toc-instructions'

/** Derived controls only; these positions never enter document history. */
export function documentTocPageLocations(model: DocumentModel, layout: Pick<DocumentLayout, 'lines' | 'pages'>): DocumentTocPageLocations {
  const paragraphs = new Map(documentTextFieldParagraphs(model).map(paragraph => [paragraph.block.id, paragraph])), output: Record<string, DocumentTocPageLocation> = {},
    lines = layout.lines.filter(line => !line.host && !line.repeatedHeader), byParagraph = new Map<string, typeof lines>()
  for (const line of lines) { const id = line.target.cellBlockId ?? line.target.blockId, values = byParagraph.get(id) ?? []; values.push(line); byParagraph.set(id, values) }
  const location = (id: string, offset: number) => {
    const paragraph = paragraphs.get(id), candidates = byParagraph.get(id) ?? [],
      line = candidates.find(line => offset >= line.start && (offset < line.end || line.start === line.end && offset === line.start))
        ?? [...candidates].reverse().find(line => offset === line.end)
    const page = line && layout.pages[line.page]
    return paragraph && line && page && !page.isParityBlank && Number.isSafeInteger(page.pageNumber) && page.pageNumber > 0
      ? { pageIndex: line.page, pageNumber: page.pageNumber, position: paragraph.absoluteStart + offset } : undefined
  }
  for (const id of paragraphs.keys()) { const value = location(id, 0); if (value) output[id] = value }
  for (const range of documentTextFieldRanges(model)) { const value = location(range.block.id, range.field.startOffset); if (value) output[range.field.id] = value }
  const names = new Map<string, Array<{ id: string; name: string; blockId: string; offset: number }>>()
  for (const bookmark of documentBookmarkMetadata(model.metadata)) if (!bookmark.host) {
    const key = documentBookmarkNameKey(bookmark.name), values = names.get(key) ?? []
    values.push({ id: bookmark.id, name: bookmark.name, blockId: bookmark.start.blockId, offset: bookmark.start.offset }); names.set(key, values)
  }
  for (const [key, values] of names) if (values.length === 1) {
    const bookmark = values[0]!, value = location(bookmark.blockId, bookmark.offset)
    if (value) { output[bookmark.id] = value; output[bookmark.name] = value; output[key] = value }
  }
  return output
}
