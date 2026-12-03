import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout } from '../layout/document-layout-types'
import { findDocumentBlock } from '../model/document-model'
import { documentNoteReferenceRecords, type DocumentNoteReferenceRecord } from '../notes/document-note-references'
import { documentModelForBlockHost } from '../services/document-block-host'
import type { DocumentWatermarkPageAnchor } from './document-watermark-page-anchors'
import { DocumentWatermarkPreparationError } from './document-watermark-preparation'

export interface DocumentWatermarkNoteReferenceSource {
  noteKind: 'footnote' | 'endnote'; noteId: string
  referenceBlockId: string; referenceRunId: string
  sourcePageIndex: number; sourcePageNumber: number
  physicalPageDelta: number; pageNumberDelta: number
}

/** Word PAGEREF in a note story names the main-body reference page. Keep
 * that observable contract separate from the physical note-body cursor. */
export function documentWatermarkNoteReferenceResolver(model: DocumentModel, layout: DocumentLayout) {
  let references: DocumentNoteReferenceRecord[] | undefined
  return (anchor: DocumentWatermarkPageAnchor): DocumentWatermarkNoteReferenceSource | undefined => {
    if (anchor.owner === 'document') return undefined
    references ??= documentNoteReferenceRecords(model)
    const noteKind = anchor.owner === 'footnotes' ? 'footnote' : 'endnote'
    const records = references.filter(reference => reference.kind === noteKind && !reference.host && !reference.linked
      && !!findDocumentBlock(documentModelForBlockHost(model, { kind: 'note', noteKind, noteId: reference.note.id }), anchor.blockId))
    if (records.length !== 1) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '注释水印缺少唯一的实际正文引用。')
    const reference = records[0]!
    const sourceLines = layout.pageContent.flatMap(content => content.lines).filter(line => !line.host && !line.repeatedHeader
      && (line.target.cellBlockId ?? line.target.blockId) === reference.block.id && line.glyphs.some(glyph =>
        glyph.note?.role === 'reference' && glyph.note.noteKind === noteKind && glyph.note.noteId === reference.note.id
        && glyph.run.id === reference.run.id))
    const indices = [...new Set(sourceLines.map(line => line.page))]
    const source = indices.length === 1 ? layout.pages.find(page => page.index === indices[0]) : undefined
    const target = layout.pages.find(page => page.index === anchor.pageIndex)
    if (!source || !target || !Number.isSafeInteger(source.pageNumber) || source.pageNumber < 1
      || !Number.isSafeInteger(target.pageNumber) || target.pageNumber < 1 || Math.abs(target.index - source.index) > 4096) {
      throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '注释水印缺少当前正文引用字符的真实物理页。')
    }
    return { noteKind, noteId: reference.note.id, referenceBlockId: reference.block.id, referenceRunId: reference.run.id,
      sourcePageIndex: source.index, sourcePageNumber: source.pageNumber,
      physicalPageDelta: target.index - source.index, pageNumberDelta: target.pageNumber - source.pageNumber }
  }
}
