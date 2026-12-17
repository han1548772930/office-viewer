import { DocBlockType, DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutStructureFragment } from '../layout/document-layout-types'
import { findDocumentBlock } from '../model/document-model'
import { isDocumentStructuredBlock } from '../model/document-structural-blocks'
import { documentModelForBlockHost } from '../services/document-block-host'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { DocumentWatermarkPreparationError } from './document-watermark-preparation'

export interface DocumentWatermarkStructureSource {
  kind: LayoutStructureFragment['kind']; row: number; columnId?: string
  consumedHeight: number; rowHeight: number; contentComplete: boolean
}

/** Native generated IDs are resolved by the Rust structure planner. This
 * cursor contains only author ownership and measured source-row progress. */
export function documentWatermarkStructurePageSource(model: DocumentModel, layout: DocumentLayout, pageIndex: number,
  host?: Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>, blockId?: string) {
  const page = layout.pages.find(page => page.index === pageIndex)
  if (!page) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '结构来源缺少真实物理页。')
  const fragments = [...(layout.structureFragments ?? []), ...(layout.auxiliaryContent ?? [])
    .filter(content => content.page === pageIndex && content.host.kind === DocHostKind.Note).flatMap(content => content.structureFragments ?? [])]
    .filter(fragment => fragment.page === pageIndex && (!blockId || fragment.blockId === blockId) && (!fragment.host || fragment.host.kind === DocHostKind.Note)
      && (!host || sameDocumentBlockHost(fragment.host, host)))
    .sort((left, right) => left.y - right.y || left.x - right.x)
  for (const fragment of fragments) {
    const scoped = fragment.host ? documentModelForBlockHost(model, fragment.host) : model
    const block = findDocumentBlock(scoped, fragment.blockId), lineTop = fragment.y - page.y
    if (!block || !isDocumentStructuredBlock(block) || block.type !== fragment.kind || !Number.isSafeInteger(fragment.row) || fragment.row < 0
      || !Number.isFinite(fragment.consumedHeight) || fragment.consumedHeight < 0 || !Number.isFinite(fragment.rowHeight)
      || fragment.rowHeight < fragment.consumedHeight || fragment.rowHeight > 1e9 || !Number.isFinite(lineTop) || lineTop < 0 || lineTop > 1e6) {
      throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '结构留白来源与当前物理行不一致。')
    }
    // A minimum-only frame follows completed author content. Partial source
    // rows continue through the ordinary line/table/break source paths.
    if (!fragment.contentComplete) continue
    if (block.type === DocBlockType.Columns) {
      const columns = block.columns!.columns
      if (fragment.columnId ? columns[fragment.row]?.id !== fragment.columnId : fragment.row !== 0) {
        throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '多栏留白游标不属于当前作者栏。')
      }
    } else if (fragment.row !== 0 || fragment.columnId !== undefined) {
      throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '装饰结构的原生行游标无效。')
    }
    const structureSource: DocumentWatermarkStructureSource = { kind: fragment.kind, row: fragment.row,
      ...(fragment.columnId ? { columnId: fragment.columnId } : {}), consumedHeight: fragment.consumedHeight,
      rowHeight: fragment.rowHeight, contentComplete: fragment.contentComplete }
    return { blockId: fragment.blockId, offset: 0, blockKind: 'structure' as const, lineTop, structureSource,
      carrier: 'headerPageField' as const,
      owner: fragment.host?.kind === DocHostKind.Note ? fragment.host.noteKind === DocNoteKind.Footnote ? 'footnotes' as const : 'endnotes' as const : 'document' as const }
  }
  return undefined
}
