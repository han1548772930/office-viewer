import type { DocumentModel } from '../../../domain/model'
import type { DocumentWatermarkModel } from '../../../domain/document-watermark'
import type { DocumentLayout, LayoutLine } from '../layout/document-layout-types'
import { createTextMeasurer } from '../layout/document-layout'
import { prepareDocumentTextLayout } from '../layout/document-text-preparation'
import { DocumentFontRegistry } from '../fonts/document-font-registry'
import { documentBlockAncestry, findDocumentBlock, runText } from '../model/document-model'
import { documentModelForBlockHost } from '../services/document-block-host'
import { prepareDocumentOutputFonts } from '../services/document-output-fonts'
import { assertDocumentWatermarkPreparation, DocumentWatermarkPreparationError, type DocumentWatermarkPreparationOptions } from './document-watermark-preparation'

export interface DocumentWatermarkPageAnchor {
  ruleId: string; pageIndex: number; sectionId: string; width: number; height: number
  blockId: string; offset: number; owner: 'document' | 'footnotes' | 'endnotes'
}
export interface DocumentWatermarkPageAnchorPlan {
  anchors: DocumentWatermarkPageAnchor[]
  /** Physical blank pages or native containers without a text anchor cannot
   * be safely projected by manufacturing paragraphs or logical PAGE fields. */
  unprojectedPages: Array<{ ruleId: string; pageIndex: number; reason: string }>
}
export function documentWatermarkPageAnchors(model: DocumentModel, author: DocumentWatermarkModel, layout: DocumentLayout): DocumentWatermarkPageAnchorPlan {
  const anchors: DocumentWatermarkPageAnchor[] = [], unprojectedPages: DocumentWatermarkPageAnchorPlan['unprojectedPages'] = []
  const anchorFor = (line: LayoutLine) => {
    if (line.repeatedHeader || line.host?.kind === 'story' || line.host?.kind === 'noteDecoration') return undefined
    const scoped = line.host ? documentModelForBlockHost(model, line.host) : model, id = line.target.cellBlockId ?? line.target.blockId
    const ancestry = documentBlockAncestry(scoped, id), block = findDocumentBlock(scoped, id)
    // Native structured-block conversion can create new paragraph ownership;
    // those placements require its source-range transform before projection.
    if (!block || ancestry?.some(block => ['columns', 'code'].includes(block.type)) || block.type === 'code' || block.metadata.codeBlock) return undefined
    const text = runText(block.runs), offset = line.start
    // Word floating drawings belong to an anchor paragraph. A later run in a
    // paragraph spanning pages is not a distinct physical-page anchor.
    if (offset !== 0) return undefined
    if (!Number.isSafeInteger(offset) || offset < 0 || offset > text.length || offset > 0 && offset < text.length
      && /[\uD800-\uDBFF]/.test(text[offset - 1]!) && /[\uDC00-\uDFFF]/.test(text[offset]!)) return undefined
    return { blockId: id, offset, owner: line.host?.kind === 'note' ? line.host.noteKind === 'footnote' ? 'footnotes' as const : 'endnotes' as const : 'document' as const }
  }
  for (const rule of author.rules) if (rule.scope.kind === 'pages') for (const page of layout.pages) {
    if (page.index + 1 < rule.scope.startPage || page.index + 1 > rule.scope.endPage) continue
    const lines = [...(layout.pageContent[page.index]?.lines ?? []), ...(layout.auxiliaryContent ?? []).filter(content => content.page === page.index && content.host.kind === 'note').flatMap(content => content.lines)]
      .sort((a, b) => a.y - b.y || a.x - b.x || a.start - b.start)
    const anchor = page.isParityBlank ? undefined : lines.map(anchorFor).find(Boolean)
    if (anchors.length + unprojectedPages.length >= 4096) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印物理页投影超过4096页对象预算。')
    if (anchor) anchors.push({ ruleId: rule.id, pageIndex: page.index, sectionId: page.sectionId, width: page.width, height: page.height, ...anchor })
    else unprojectedPages.push({ ruleId: rule.id, pageIndex: page.index, reason: page.isParityBlank ? 'parityBlank' : 'noNativeTextAnchor' })
  }
  return { anchors, unprojectedPages }
}
export async function prepareDocumentWatermarkPageAnchors(model: DocumentModel, author: DocumentWatermarkModel, options: DocumentWatermarkPreparationOptions): Promise<DocumentWatermarkPageAnchorPlan> {
  assertDocumentWatermarkPreparation(options)
  if (!author.rules.some(rule => rule.scope.kind === 'pages')) return { anchors: [], unprojectedPages: [] }
  const host = document, registry = new DocumentFontRegistry(host)
  try {
    const fonts = await registry.prepare(model, { signal: options.signal, deadline: options.deadline, isCurrent: options.isCurrent, maximumBytes: options.maxWorkingBytes })
    await prepareDocumentOutputFonts(model, { ...options, hostDocument: host, resolveFont: fonts.resolveFont })
    assertDocumentWatermarkPreparation(options)
    const layout = await prepareDocumentTextLayout(model, createTextMeasurer(host, true), { documentId: model.id ?? 'docs-watermark-export',
      modelRevision: 0, signal: options.signal, deadline: options.deadline, isCurrent: options.isCurrent, fonts }), result = documentWatermarkPageAnchors(model, author, layout)
    await new Promise<void>(resolve => setTimeout(resolve, 0)); assertDocumentWatermarkPreparation(options)
    return result
  } finally { registry.dispose() }
}
