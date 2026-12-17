import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentParagraphStyle } from '../../../domain/model'
import { DOCUMENT_PARAGRAPH_AUTO_SPACING } from '../model/document-paragraph-spacing'
import { blockNumberingId } from '../model/document-numbering'
import { isDocumentStructuredBlock, isDocumentTextBlock } from '../model/document-structural-blocks'

export interface DocumentSpacingParagraph {
  style: DocumentParagraphStyle
  styleId: string
  numberingId?: string
}
function record(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}
/** Style identity is independent of equal formatting and numbering depth. */
export function documentParagraphStyleIdentity(paragraph: { metadata?: Record<string, unknown>; type?: string; level?: number }): string {
  const metadata = paragraph.metadata ?? {}
  if (typeof metadata.documentParagraphStyleIdentity === 'string') return metadata.documentParagraphStyleIdentity
  const publicSource = record(record(metadata.univerBodyParagraphSource).paragraph)
  const office = record(record(metadata.source).details), officeStyle = record(office.style)
  const styleId = publicSource.styleId ?? record(metadata.univerParagraphPaginationResolution).styleId
    ?? metadata.styleId ?? record(metadata.officeParagraphSpacingSource).styleId ?? office.styleId ?? officeStyle.styleId ?? record(metadata.style).styleId
  if (typeof styleId === 'string' && styleId) return `style:${styleId}`
  if (typeof metadata.namedStyleType === 'string') return `named:${metadata.namedStyleType}`
  return paragraph.type === DocBlockType.Heading ? `named:heading${paragraph.level ?? 1}` : 'named:normal'
}
export function documentBlockSpacingParagraph(block: DocumentBlock | undefined): DocumentSpacingParagraph | undefined {
  if (!block || !isDocumentTextBlock(block) || isDocumentStructuredBlock(block)) return undefined
  return documentParagraphSpacingInput(block, blockNumberingId(block))
}
export function documentParagraphSpacingInput(paragraph: { style: DocumentParagraphStyle; metadata?: Record<string, unknown>; type?: string; level?: number }, numberingId?: string): DocumentSpacingParagraph {
  const metadata = paragraph.metadata ?? {}, nativeId = record(metadata.numbering).numId ?? record(record(metadata.numberingDefinition).instance).numId
  return { style: paragraph.style, styleId: documentParagraphStyleIdentity(paragraph),
    numberingId: numberingId ?? (typeof metadata.numberingListId === 'string' ? metadata.numberingListId
      : typeof nativeId === 'number' && nativeId > 0 ? `num-${nativeId}` : undefined) }
}
const sameStyle = (a: DocumentSpacingParagraph, b: DocumentSpacingParagraph | undefined) => !!b && a.styleId === b.styleId
const sameList = (a: DocumentSpacingParagraph, b: DocumentSpacingParagraph | undefined) => sameStyle(a, b)
  && a.numberingId !== undefined && a.numberingId === b!.numberingId
const after = (paragraph: DocumentSpacingParagraph, next: DocumentSpacingParagraph | undefined, tableCellEnd = false) =>
  paragraph.style.contextualSpacing && sameStyle(paragraph, next)
    || paragraph.style.afterAutoSpacing && (sameList(paragraph, next) || tableCellEnd)
    ? 0 : paragraph.style.afterAutoSpacing ? DOCUMENT_PARAGRAPH_AUTO_SPACING : paragraph.style.spaceAfter

/** ONLYOFFICE's paragraph spacing rules use resolved styles without mutating
 * the author's distances. The preceding after-space is already consumed. */
export function resolveDocumentParagraphSpacing(paragraph: DocumentSpacingParagraph, previous?: DocumentSpacingParagraph,
  next?: DocumentSpacingParagraph, options: { collapse?: boolean; hostStart?: boolean; tableCellEnd?: boolean } = {}) {
  const suppressedBefore = paragraph.style.contextualSpacing && sameStyle(paragraph, previous)
    || paragraph.style.beforeAutoSpacing && (sameList(paragraph, previous) || options.hostStart)
  const before = suppressedBefore ? 0 : paragraph.style.beforeAutoSpacing ? DOCUMENT_PARAGRAPH_AUTO_SPACING : paragraph.style.spaceBefore
  const preceding = previous ? after(previous, paragraph) : 0
  return { spaceBefore: previous && options.collapse !== false ? Math.max(0, before - preceding) : before,
    spaceAfter: after(paragraph, next, options.tableCellEnd) }
}

/** Breaks, tables and object containers stop sibling adjacency. */
export function documentBlockParagraphSpacing(blocks: readonly DocumentBlock[], index: number, collapse = true, tableCellEnd = false) {
  const block = blocks[index]!, paragraph = documentBlockSpacingParagraph(block)
  return paragraph ? resolveDocumentParagraphSpacing(paragraph, documentBlockSpacingParagraph(blocks[index - 1]),
    documentBlockSpacingParagraph(blocks[index + 1]), { collapse, hostStart: index === 0, tableCellEnd })
    : { spaceBefore: block.style.spaceBefore, spaceAfter: block.style.spaceAfter }
}
