import { documentNotesByKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutNoteDecoration } from '../layout/document-layout-types'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { DocumentWatermarkPreparationError } from './document-watermark-preparation'
import type { DocumentWatermarkSourceAnchor } from './document-watermark-page-anchors'

type NoteHost = Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>
export interface DocumentWatermarkNoteDecorationSource {
  noteKind: NoteHost['noteKind']; noteId: string; decoration: LayoutNoteDecoration['kind']
  sourcePageIndex: number; sourcePageNumber: number; physicalPageDelta: number; pageNumberDelta: number
}

/** A separator/notice can occupy a whole physical page before or after its
 * note. Its invocation names a unique normal-note source, rather than placing
 * a duplicate bookmark into the repeating special story. */
export function documentWatermarkNoteDecorationPageSource(model: DocumentModel, layout: DocumentLayout, pageIndex: number,
  sourceOnNotePage: (page: number, host: NoteHost) => DocumentWatermarkSourceAnchor | undefined) {
  const target = layout.pages.find(page => page.index === pageIndex)
  if (!target) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '注释分隔来源缺少真实物理页。')
  for (const decoration of (layout.noteDecorations ?? []).filter(content => content.page === pageIndex && content.sourceNoteId)) {
    const notes = documentNotesByKind(model, decoration.noteKind)
    const note = notes?.[decoration.sourceNoteId!]
    if (!note || note.id !== decoration.sourceNoteId || !['separator', 'continuationSeparator', 'continuationNotice'].includes(decoration.kind)) {
      throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '分页分隔内容的原始注释归属已失效。')
    }
    const host: NoteHost = { kind: 'note', noteKind: decoration.noteKind, noteId: note.id }
    const pages = [...new Set((layout.auxiliaryContent ?? []).filter(content => sameDocumentBlockHost(content.host, host)).map(content => content.page))]
      .sort((left, right) => Math.abs(left - pageIndex) - Math.abs(right - pageIndex) || left - right)
    for (const index of pages) {
      const sourcePage = layout.pages.find(page => page.index === index)
      if (!sourcePage || !Number.isSafeInteger(sourcePage.pageNumber) || sourcePage.pageNumber < 1
        || !Number.isSafeInteger(target.pageNumber) || target.pageNumber < 1 || Math.abs(index - pageIndex) > 4096) {
        throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '分页分隔内容的源页或页差无效。')
      }
      const source = sourceOnNotePage(index, host)
      if (!source) continue
      const noteDecorationSource: DocumentWatermarkNoteDecorationSource = { noteKind: decoration.noteKind, noteId: note.id,
        decoration: decoration.kind, sourcePageIndex: index, sourcePageNumber: sourcePage.pageNumber,
        physicalPageDelta: pageIndex - index, pageNumberDelta: target.pageNumber - sourcePage.pageNumber }
      return { ...source, carrier: 'headerPageField' as const, noteDecorationSource }
    }
  }
  return undefined
}
