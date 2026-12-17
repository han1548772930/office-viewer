import { DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutNoteDecoration } from '../layout/document-layout-types'
import { findDocumentBlock, runText } from '../model/document-model'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentModelForBlockHost } from '../services/document-block-host'
import type { DocumentWatermarkPageAnchor } from './document-watermark-page-anchors'
import { DocumentWatermarkPreparationError } from './document-watermark-preparation'

export interface DocumentWatermarkNoteDecorationProjection {
  noteKind: 'footnote'; noteId: string; decoration: 'separator'
  fragments: Array<{ pageIndex: number; pageNumber: number; lineTop: number; height: number; blockId: string; offset: number }>
}

/** Word's special separator is one repeating story. If the real editor flow
 * spans pages, its complete author content needs the consuming note's native
 * flow instead. Every invocation is included because the source is shared. */
export function documentWatermarkNoteDecorationProjections(model: DocumentModel, layout: DocumentLayout,
  anchors: readonly DocumentWatermarkPageAnchor[]): DocumentWatermarkNoteDecorationProjection[] {
  const pages = new Set(anchors.map(anchor => anchor.pageIndex))
  const separators = (layout.noteDecorations ?? []).filter(fragment => fragment.noteKind === DocNoteKind.Footnote && fragment.kind === 'separator')
  if (!separators.some(fragment => pages.has(fragment.page) && (fragment.continuedBefore || fragment.continuedAfter))) return []
  const source = documentModelForBlockHost(model, { kind: 'noteDecoration', noteKind: 'footnote', decoration: 'separator' })
  const groups = new Map<string, LayoutNoteDecoration[]>()
  for (const fragment of separators) {
    const note = fragment.sourceNoteId && model.footnotes?.[fragment.sourceNoteId]
    if (!note || note.id !== fragment.sourceNoteId) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '跨页脚注分隔内容缺少当前真实注释。')
    const values = groups.get(note.id) ?? []; values.push(fragment); groups.set(note.id, values)
  }
  if (groups.size > 4096 || separators.length > 4096) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '脚注分隔页流超过4096个来源预算。')
  return [...groups].map(([noteId, values]) => ({ noteKind: 'footnote' as const, noteId, decoration: 'separator' as const,
    fragments: values.sort((left, right) => left.page - right.page).map(fragment => {
      const page = layout.pages.find(page => page.index === fragment.page), line = fragment.lines[0]
      const image = fragment.images[0], divider = fragment.dividers[0]
      const blockId = line?.target.cellBlockId ?? line?.target.blockId
        ?? image?.anchor?.target.cellBlockId ?? image?.anchor?.target.blockId ?? image?.blockId ?? divider?.blockId
        ?? fragment.tableFragments[0]?.tableId ?? fragment.structureFragments?.[0]?.blockId ?? fragment.sourceBreaks?.[0]?.blockId
      const block = blockId && findDocumentBlock(source, blockId), offset = line?.start ?? 0
      if (!page || !Number.isSafeInteger(page.pageNumber) || page.pageNumber < 1 || !block
        || !Number.isFinite(fragment.y) || fragment.y - page.y < 0 || fragment.y - page.y > 1e6
        || !Number.isFinite(fragment.height) || fragment.height < 0 || fragment.height > 1e6
        || !isDocumentTextBoundary(runText(block.runs), offset)) {
        throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '脚注分隔页流的实际来源、文本边界或几何已失效。')
      }
      return { pageIndex: page.index, pageNumber: page.pageNumber, lineTop: fragment.y - page.y,
        height: fragment.height, blockId: block.id, offset }
    }) }))
}
