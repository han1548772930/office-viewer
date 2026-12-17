import { documentNotesByKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { documentBlockAncestry } from '../model/document-model'
import { documentNoteReferenceRunMatches, materializeDocumentNoteReferenceMarker } from '../model/document-note-reference'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { noteDocumentRevisionTextEdit } from '../model/document-revisions'
import { transformDocumentTextFieldsForBlockEdit } from '../model/document-text-fields'
import { transformDocumentCommentAnchorsForTextEdit } from '../comments/thread-comments'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../services/document-block-host'
import { documentBlockChildContainers } from '../model/document-structural-blocks'
import { transformContentControlsForBlockEdit } from '../services/content-controls'
import { documentNoteReferenceHosts } from './document-note-references'
import { resolveDocumentNoteLabels, type DocumentNoteLabel } from './document-note-numbering'

/** Source text is a compatibility cache. eachPage uses physical-page labels in the layout DTO. */
export function renumberDocumentNotes(model: DocumentModel): void {
  const labels = resolveDocumentNoteLabels(model)
  const byBlock = new Map<string, DocumentNoteLabel[]>()
  for (const label of labels.values()) {
    const list = byBlock.get(label.reference.block.id) ?? []
    list.push(label); byBlock.set(label.reference.block.id, list)
  }
  for (const entry of documentNoteReferenceHosts(model)) {
    if (entry.linked) continue
    const scoped = entry.host ? documentModelForBlockHost(model, entry.host, true) : model
    let changed = false
    const visit = (blocks: DocumentModel['blocks']) => {
      for (const block of blocks) {
        // Resolve every marker first so earlier legacy notes contribute ranks
        // even when their generated labels do not change in this transaction.
        for (const run of block.runs) {
          const label = byBlock.get(block.id)?.find(label => documentNoteReferenceRunMatches(run, label.reference.note, label.reference.kind))
          if (label && materializeDocumentNoteReferenceMarker(run, label.reference.note, label.reference.kind)) changed = true
        }
        let offset = 0
        for (const run of block.runs) {
          const label = byBlock.get(block.id)?.find(label => documentNoteReferenceRunMatches(run, label.reference.note, label.reference.kind))
          if (label) {
            const note = documentNotesByKind(model, label.reference.kind)![label.reference.note.id]!
            note.referenceBlockId = block.id; note.referenceRunId = run.id
            if (label.label !== run.text) {
              const end = offset + run.text.length
              const futureNoteReferences = documentNoteReferenceOffsets(block.runs.map(entry => entry === run ? { ...entry, text: label.label } : entry))
              transformDocumentTextFieldsForBlockEdit(block, offset, end, label.label, undefined, scoped, futureNoteReferences)
              transformContentControlsForBlockEdit(scoped, block.id, offset, end, label.label.length, undefined, true,
                { projectedNoteReferences: futureNoteReferences, noteReferenceLabelRunId: run.id })
              const sourceNoteReferences = documentNoteReferenceOffsets(block.runs)
              const rank = sourceNoteReferences.findIndex(reference => reference.runId === run.id)
              if (rank < 0) throw new RangeError('注释编号更新缺少真实引用序位。')
              // This is generated label geometry, not new authored text.
              // Preserve the full reference span: a character diff such as
              // 10 -> 11 would otherwise put an endpoint inside the atom.
              noteDocumentRevisionTextEdit(model, block.id, { start: offset, end, text: label.label,
                sourceNoteRanks: { start: rank, end: rank + 1 }, afterNoteReferences: futureNoteReferences }, true)
              run.text = label.label
              transformDocumentCommentAnchorsForTextEdit(scoped, block.id, offset, end, label.label, Date.now(), sourceNoteReferences)
              for (const ancestor of documentBlockAncestry(scoped, block.id) ?? []) delete ancestor.metadata.html
              changed = true
            }
          }
          offset += run.text.length
        }
        for (const container of documentBlockChildContainers(block)) visit(container)
      }
    }
    visit(scoped.blocks)
    if (changed && entry.host) applyDocumentBlockHostModel(model, entry.host, scoped)
  }
}
