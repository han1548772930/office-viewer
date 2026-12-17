import { DocBlockType, DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutSourceBreak } from '../layout/document-layout-types'
import { findDocumentBlock } from '../model/document-model'
import { documentModelForBlockHost } from '../services/document-block-host'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { DocumentWatermarkPreparationError } from './document-watermark-preparation'

export interface DocumentWatermarkBreakSource {
  kind: LayoutSourceBreak['kind']
  side: LayoutSourceBreak['side']
  transition: LayoutSourceBreak['transition']
}
export interface DocumentWatermarkBreakAdjustment {
  blockId: string; owner: 'document' | 'footnotes' | 'endnotes'
  precedingSectionId?: string; followingSectionId?: string
  /** The current flow publishes an empty page after the final author break. */
  retainTrailingPage?: boolean
}

/** Redundant page/section boundaries must retain the same two physical pages
 * in Office. The current flow records reuse, so no second pagination guess is needed. */
export function documentWatermarkBreakAdjustments(model: DocumentModel, layout: DocumentLayout): DocumentWatermarkBreakAdjustment[] {
  const adjustments = new Map<string, DocumentWatermarkBreakAdjustment>()
  const sources = [...(layout.sourceBreaks ?? []), ...(layout.auxiliaryContent ?? [])
    .filter(content => content.host.kind === DocHostKind.Note).flatMap(content => content.sourceBreaks ?? [])]
  for (const source of sources.filter(source => source.side === 'after')) {
    const scoped = source.host ? documentModelForBlockHost(model, source.host) : model
    if (source.host && source.host.kind !== DocHostKind.Note) continue
    const owner = source.host?.kind === DocHostKind.Note ? source.host.noteKind === DocNoteKind.Footnote ? 'footnotes' as const : 'endnotes' as const : 'document' as const
    let blockId: string | undefined, precedingSectionId: string | undefined, followingSectionId: string | undefined
    if (source.kind === 'pageBreak' && source.transition === 'none') {
      const index = scoped.blocks.findIndex(block => block.id === source.blockId)
      if (index < 1 || scoped.blocks[index - 1]?.type !== DocBlockType.SectionBreak) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '复用分页符缺少原生分节来源。')
      blockId = source.blockId; precedingSectionId = scoped.blocks[index - 1]!.id
    } else if (source.replacesPageBreakId) { blockId = source.replacesPageBreakId; followingSectionId = source.blockId }
    const retainTrailingPage = source.kind === 'pageBreak' && source.transition === 'page'
      && scoped.blocks.at(-1)?.id === source.blockId
    if (retainTrailingPage) blockId ??= source.blockId
    if (!blockId) continue
    const block = findDocumentBlock(scoped, blockId)
    if (block?.type !== DocBlockType.PageBreak) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '复用分节边界缺少相邻原始分页符。')
    const key = `${owner}/${blockId}`, existing = adjustments.get(key)
    adjustments.set(key, { ...existing, blockId, owner, ...(precedingSectionId ? { precedingSectionId } : {}),
      ...(followingSectionId ? { followingSectionId } : {}), ...(retainTrailingPage ? { retainTrailingPage: true } : {}) })
  }
  return [...adjustments.values()]
}

/** Use a published source position on this page. In particular, a trailing
 * blank page belongs to the after side of its final break, not a guessed PAGE. */
export function documentWatermarkBreakPageSource(model: DocumentModel, layout: DocumentLayout, pageIndex: number,
  host?: Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>) {
  const page = layout.pages.find(page => page.index === pageIndex)
  if (!page) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '分页符来源缺少真实物理页。')
  const sources = [...(layout.sourceBreaks ?? []), ...(layout.auxiliaryContent ?? [])
    .filter(content => content.page === pageIndex && content.host.kind === DocHostKind.Note).flatMap(content => content.sourceBreaks ?? [])]
    .filter(source => source.page === pageIndex && (!source.host || source.host.kind === DocHostKind.Note)
      && (!host || sameDocumentBlockHost(source.host, host)))
    .sort((left, right) => Number(left.side === 'after') - Number(right.side === 'after') || left.y - right.y || left.x - right.x)
  for (const source of sources) {
    const scoped = source.host ? documentModelForBlockHost(model, source.host) : model
    const block = findDocumentBlock(scoped, source.blockId), lineTop = source.y - page.y
    if (!block || block.type !== source.kind || !['pageBreak', 'columnBreak', 'sectionBreak'].includes(source.kind)
      || !['before', 'after'].includes(source.side) || !['none', 'column', 'page'].includes(source.transition) || !Number.isFinite(lineTop) || lineTop < 0 || lineTop > 1e6) {
      throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '分页符来源与当前原生边界不一致。')
    }
    return { blockId: source.blockId, offset: 0, blockKind: 'break' as const, lineTop,
      breakSource: { kind: source.kind, side: source.replacesPageBreakId ? 'after' : source.side, transition: source.transition } satisfies DocumentWatermarkBreakSource,
      carrier: 'headerPageField' as const,
      owner: source.host?.kind === DocHostKind.Note ? source.host.noteKind === DocNoteKind.Footnote ? 'footnotes' as const : 'endnotes' as const : 'document' as const }
  }
  return undefined
}
