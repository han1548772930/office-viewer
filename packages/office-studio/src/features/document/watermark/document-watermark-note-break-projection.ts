import { DocBlockType, DocHostKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutAuxiliaryContent, LayoutSourceBreak } from '../layout/document-layout-types'
import { findDocumentBlock } from '../model/document-model'
import { documentStoredBlockHosts, sameDocumentBlockHost } from '../model/document-block-host'
import { documentBlockChildContainers } from '../model/document-structural-blocks'
import { documentModelForBlockHost } from '../services/document-block-host'
import { DocumentWatermarkPreparationError } from './document-watermark-preparation'

export interface DocumentWatermarkNoteBreakProjection {
  noteKind: 'footnote' | 'endnote'; noteId: string; blockId: string
  beforePageIndex: number; afterPageIndex: number
  beforePageNumber: number; afterPageNumber: number
  columnWidth: number; availableHeight: number
  beforeTop: number; afterTop: number
  pageWidth: number; pageHeight: number
}

function invalid(reason: string): never {
  throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', `注释分页投影来源无效：${reason}`)
}
export function documentHasAuthoredNotePageBreaks(model: DocumentModel): boolean {
  const visit = (blocks: readonly DocumentBlock[], depth: number): boolean => {
    if (depth > 64) invalid('作者内容嵌套')
    return blocks.some(block => block.type === DocBlockType.PageBreak
      || documentBlockChildContainers(block).some(children => visit(children, depth + 1)))
  }
  return documentStoredBlockHosts(model).some(content => content.host.kind === DocHostKind.Note && visit(content.blocks, 0))
}

/** Native note stories treat page-break runs as flow content. Publish the
 * actual remaining column extent instead of inventing a second paginator. */
export function documentWatermarkNoteBreakProjections(model: DocumentModel,
  layout: DocumentLayout): DocumentWatermarkNoteBreakProjection[] {
  if (layout.inspectionHost) invalid('独立检查页')
  const sources = (layout.auxiliaryContent ?? []).filter(content => content.host.kind === DocHostKind.Note)
  const result: DocumentWatermarkNoteBreakProjection[] = [], seen = new Set<string>()
  for (const content of sources) {
    const host = content.host
    if (host.kind !== DocHostKind.Note) continue
    for (const before of content.sourceBreaks ?? []) {
      if (before.kind !== 'pageBreak' || before.side !== 'before' || before.transition !== 'page') continue
      const key = `${host.noteKind}/${host.noteId}/${before.blockId}`
      if (seen.has(key)) invalid('重复的作者分页符')
      seen.add(key)
      const scoped = documentModelForBlockHost(model, host)
      if (findDocumentBlock(scoped, before.blockId)?.type !== DocBlockType.PageBreak) invalid('作者节点已变化')
      const afters: Array<{ source: LayoutSourceBreak; content: LayoutAuxiliaryContent }> = []
      for (const target of sources) if (sameDocumentBlockHost(target.host, host)) {
        for (const source of target.sourceBreaks ?? []) if (source.blockId === before.blockId && source.side === 'after') {
          afters.push({ source, content: target })
        }
      }
      if (afters.length !== 1) invalid('分页符缺少唯一的后侧游标')
      const after = afters[0]!.source
      const page = layout.pages.find(page => page.index === before.page)
      const next = layout.pages.find(page => page.index === after.page)
      const column = content.columns?.find(column => column.index === (before.column ?? 0))
      if (!page || !next || !column || after.transition !== 'page' || after.page !== before.page + 1
        || before.host && !sameDocumentBlockHost(before.host, host)
        || after.host && !sameDocumentBlockHost(after.host, host)) invalid('物理页或列来源')
      const availableHeight = column.y + column.height - before.y
      const beforeTop = before.y - page.y, afterTop = after.y - next.y
      const geometry = [availableHeight, column.width, beforeTop, afterTop, page.width, page.height]
      if (geometry.some(value => !Number.isFinite(value) || value < 0 || value > 1e6)
        || column.width < 1 || page.width < 1 || page.height < 1
        || availableHeight > page.height + 1e-6 || column.width > page.width + 1e-6
        || beforeTop > page.height + 1e-6 || afterTop > next.height + 1e-6
        || before.y < column.y - 1e-6 || before.y > column.y + column.height + 1e-6) invalid('可用高度或列几何')
      if (result.length >= 4096) invalid('4096 个物理流切点预算')
      result.push({ noteKind: host.noteKind, noteId: host.noteId, blockId: before.blockId,
        beforePageIndex: before.page, afterPageIndex: after.page,
        beforePageNumber: page.pageNumber, afterPageNumber: next.pageNumber,
        columnWidth: column.width, availableHeight, beforeTop, afterTop,
        pageWidth: page.width, pageHeight: page.height })
    }
  }
  return result.sort((left, right) => left.beforePageIndex - right.beforePageIndex || left.beforeTop - right.beforeTop)
}
