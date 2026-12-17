import { isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { blockAtPoint, clampPoint, collapsedSelection, createParagraph, createRun, documentBlockAncestry, findDocumentBlock,
  findDocumentBlockContainer, runText, textTargets, type DocumentPoint, type DocumentSelection } from '../model/document-model'
import { documentBlockChildContainers, isDocumentTextBlock } from '../model/document-structural-blocks'
import { documentDefaultStyle } from '../model/document-default-style'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentNotePermissionTargets } from '../permissions/document-note-permissions'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { reconcileDocumentTableAnchors } from './document-table-anchors'
import { replaceSelectionText } from './document-text-replacement'
import { reconcileDocumentNotesAfterStructure } from '../notes/document-notes'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { documentNoteReferenceRunMatches } from '../model/document-note-reference'
import { transformDocumentTextFieldsForBlockEdit } from '../model/document-text-fields'
import { transformDocumentCommentAnchorsForTextEdit } from '../comments/thread-comments'
import { transformContentControlsForBlockEdit } from './content-controls'
import { documentNeedsRevisionBoundaryJournal, noteDocumentRevisionBlockBoundaryEdit, noteDocumentRevisionTextEdit } from '../model/document-revisions'
import { documentRevisionParagraphBoundaries, documentRevisionParagraphBoundary } from '../model/document-revision-block-boundaries'
import { documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'

/** A transient plan captured from the public stream. Every entry addresses the
 * sole domain tree by stable IDs; no public DTO is retained as a second model. */
export interface DocumentPublicRangeDeletePlan {
  textRanges: Array<{ paragraphId: string; startOffset: number; endOffset: number }>
  removeBlockIds: string[]
  merges: Array<{ leftParagraphId: string; rightParagraphId: string }>
  emptyNotes: Array<{ runId: string; kind: 'footnote' | 'endnote'; noteId: string }>
}

/** Shared input publication can keep an unrelated caret on its surviving ID.
 * Offsets follow clipped text and left-to-right CR merges before final clamp. */
export function mapDocumentPublicRangeSelection(before: DocumentModel, after: DocumentModel, selection: DocumentSelection,
  plan: DocumentPublicRangeDeletePlan, clamp = true): DocumentSelection {
  const source = textTargets(before), targets = textTargets(after), byId = new Map(targets.map(target => [target.cellBlockId ?? target.blockId, target]))
  const lengths = new Map(source.map(target => [target.cellBlockId ?? target.blockId, runText(blockAtPoint(before, target)!.runs).length]))
  for (const range of plan.textRanges) lengths.set(range.paragraphId, lengths.get(range.paragraphId)! - (range.endOffset - range.startOffset))
  const map = (point: DocumentPoint): DocumentPoint => {
    const sourceId = point.cellBlockId ?? point.blockId
    let id = sourceId, offset = point.offset
    for (const range of plan.textRanges) if (range.paragraphId === id && offset > range.startOffset) offset -= Math.min(offset, range.endOffset) - range.startOffset
    const mergedLengths = new Map(lengths)
    for (const merge of plan.merges) {
      const prefix = mergedLengths.get(merge.leftParagraphId) ?? 0
      if (id === merge.leftParagraphId) id = merge.rightParagraphId
      else if (id === merge.rightParagraphId) offset += prefix
      mergedLengths.set(merge.rightParagraphId, prefix + (mergedLengths.get(merge.rightParagraphId) ?? 0)); mergedLengths.delete(merge.leftParagraphId)
    }
    const target = byId.get(id)
    if (target) return clamp ? clampPoint(after, { ...target, offset }) : { ...target, offset }
    const at = source.findIndex(target => (target.cellBlockId ?? target.blockId) === sourceId)
    const next = source.slice(at + 1).map(target => byId.get(target.cellBlockId ?? target.blockId)).find(Boolean)
    if (next) return { ...next, offset: 0 }
    const previous = source.slice(0, Math.max(at, 0)).reverse().map(target => byId.get(target.cellBlockId ?? target.blockId)).find(Boolean)
    if (previous) return { ...previous, offset: runText(blockAtPoint(after, previous)!.runs).length }
    return clampPoint(after, point)
  }
  return { anchor: map(selection.anchor), focus: map(selection.focus) }
}

function selectionFor(model: DocumentModel, id: string, start: number, end = start): DocumentSelection {
  const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === id)
  if (!target) throw new RangeError('公开范围删除的来源段落不存在。')
  return { anchor: { ...target, offset: start }, focus: { ...target, offset: end } }
}

function removeBlocks(model: DocumentModel, ids: readonly string[], fallback: DocumentSelection, context: DocumentPermissionContext): DocumentSelection {
  if (!ids.length) return fallback
  if (new Set(ids).size !== ids.length) throw new TypeError('公开范围删除不能重复删除同一个块。')
  const before = cloneModel(model), journal = documentNeedsRevisionBoundaryJournal(model), entries = ids.map(id => {
    const block = findDocumentBlock(model, id), container = findDocumentBlockContainer(model, id)
    if (!block || !container) throw new RangeError('公开范围删除的来源块不存在。')
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForBlock(model, id))
    const descendants = new Set<string>()
    const visit = (value: typeof block) => { descendants.add(value.id); for (const children of documentBlockChildContainers(value)) for (const child of children) visit(child) }
    visit(block)
    for (const target of textTargets(model).filter(target => descendants.has(target.cellBlockId ?? target.blockId))) {
      const selection = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: runText(blockAtPoint(model, target)!.runs).length } }
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, selection))
      assertDocumentTextSelectionEditable(model, selection)
    }
    for (const ancestor of documentBlockAncestry(model, id) ?? []) delete ancestor.metadata.html
    return { block, container, originals: [...container], boundaries: journal ? documentRevisionParagraphBoundaries([block]) : undefined }
  })
  for (const { block, container } of entries) {
    const at = container.indexOf(block)
    if (at < 0) throw new RangeError('公开范围删除的块归属已改变。')
    container.splice(at, 1)
  }
  const defaults = documentDefaultStyle(model)
  for (const container of new Set(entries.map(entry => entry.container))) if (!container.length) {
    const paragraph = createParagraph('', defaults.text); paragraph.style = { ...defaults.paragraph }; container.push(paragraph)
  }
  if (!textTargets(model).length) {
    const paragraph = createParagraph('', defaults.text); paragraph.style = { ...defaults.paragraph }; model.blocks.push(paragraph)
  }
  if (journal) {
    const containers = new Map(entries.map(entry => [entry.container, documentRevisionParagraphBoundaries(entry.container)]))
    for (const { block, container, originals, boundaries } of entries) {
      if (!boundaries?.length) continue
      const after = containers.get(container)!, index = originals.indexOf(block)
      const nextIds = new Set(textTargets({ blocks: originals.slice(index + 1) }).map(target => target.cellBlockId ?? target.blockId))
      const previousIds = new Set(textTargets({ blocks: originals.slice(0, index) }).map(target => target.cellBlockId ?? target.blockId))
      const next = after.find(paragraph => nextIds.has(paragraph.id)), previous = after.filter(paragraph => previousIds.has(paragraph.id)).at(-1)
      const destination = next ?? previous ?? after[0]
      if (!destination) throw new RangeError('公开范围删除缺少同一容器的修订恢复段落。')
      noteDocumentRevisionBlockBoundaryEdit(model, { kind: 'remove', before: boundaries, after: [destination],
        destination: documentRevisionParagraphBoundary(destination, next || !previous ? 0 : destination.text.length,
          next || !previous ? undefined : destination.noteReferences.length, undefined, !next && !!previous),
      })
    }
  }
  const next = collapsedSelection(clampPoint(model, fallback.focus))
  reconcileDocumentTableAnchors(before, model, next)
  return next
}

/** Text clipping, complete structures and surviving CR ownership commit once
 * through the editor transaction. Independent containers never become a flat table. */
export function deleteDocumentPublicRangePlan(model: DocumentModel, plan: DocumentPublicRangeDeletePlan,
  selection: DocumentSelection, context: DocumentPermissionContext): DocumentSelection {
  if (!plan || !Array.isArray(plan.textRanges) || !Array.isArray(plan.removeBlockIds) || !Array.isArray(plan.merges) || !Array.isArray(plan.emptyNotes)
    || plan.textRanges.length + plan.removeBlockIds.length + plan.merges.length + plan.emptyNotes.length > 2_000_000) throw new TypeError('公开范围删除计划无效。')
  let next = selection
  for (const range of plan.textRanges) {
    if (!range || typeof range.paragraphId !== 'string' || !range.paragraphId || !Number.isSafeInteger(range.startOffset)
      || !Number.isSafeInteger(range.endOffset) || range.startOffset < 0 || range.endOffset < range.startOffset) throw new TypeError('公开范围删除的文字区间无效。')
    const selection = selectionFor(model, range.paragraphId, range.startOffset, range.endOffset)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, selection))
    next = replaceSelectionText(model, selection, '')
  }
  next = removeBlocks(model, plan.removeBlockIds, next, context)
  for (const merge of plan.merges) {
    if (!merge || typeof merge.leftParagraphId !== 'string' || typeof merge.rightParagraphId !== 'string') throw new TypeError('公开范围删除的段落合并无效。')
    const left = findDocumentBlock(model, merge.leftParagraphId), right = findDocumentBlock(model, merge.rightParagraphId)
    const container = left && findDocumentBlockContainer(model, left.id)
    if (!left || !right || !container || !isDocumentTextBlock(left) || !isDocumentTextBlock(right)
      || container !== findDocumentBlockContainer(model, right.id) || container.indexOf(right) !== container.indexOf(left) + 1) throw new RangeError('公开范围删除不能合并独立的结构容器。')
    const selection = { anchor: selectionFor(model, left.id, runText(left.runs).length).anchor,
      focus: selectionFor(model, right.id, 0).focus }
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, selection))
    next = replaceSelectionText(model, selection, '', undefined, { preserveEndParagraph: true })
  }
  for (const note of plan.emptyNotes) {
    if (!note || !isDocumentNoteKind(note.kind) || typeof note.noteId !== 'string' || typeof note.runId !== 'string') throw new TypeError('公开范围删除的注释引用无效。')
    const target = textTargets(model).find(target => blockAtPoint(model, target)!.runs.some(run => run.id === note.runId))
    if (!target) continue
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', [
      ...permissionTargetsForBlock(model, target.cellBlockId ?? target.blockId), ...documentNotePermissionTargets(model, note.kind, note.noteId),
    ])
    // A scoped header/note model deliberately has no global note registry.
    // Remove the addressed atom here; the full editor candidate owns note
    // bodies, nested resources, locks, permissions and numbering together.
    const block = blockAtPoint(model, target)!, run = block.runs.find(run => run.id === note.runId)!, sourceMarkers = documentNoteBodyMarkerCollection(block)
    const references = documentNoteReferenceOffsets(block.runs), reference = references.find(reference => reference.runId === run.id)
    if (run.text || !reference || !documentNoteReferenceRunMatches(run, { id: note.noteId, text: '',
      referenceBlockId: block.id, referenceRunId: note.runId }, note.kind)) throw new RangeError('公开范围删除的空注释引用已改变。')
    const futureRuns = block.runs.filter(value => value.id !== run.id)
    if (!futureRuns.length) futureRuns.push(createRun('', documentDefaultStyle(model).text))
    const projected = documentNoteReferenceOffsets(futureRuns)
    transformContentControlsForBlockEdit(model, block.id, reference.startOffset, reference.endOffset, 0, undefined, false,
      { projectedNoteReferences: projected })
    transformDocumentTextFieldsForBlockEdit(block, reference.startOffset, reference.endOffset, '', undefined, model, projected)
    const rank = references.findIndex(item => item.runId === run.id)
    noteDocumentRevisionTextEdit(model, block.id, { start: reference.startOffset, end: reference.endOffset, text: '',
      beforeRuns: block.runs, trackableInsertion: false, sourceNoteRanks: { start: rank, end: rank + 1 }, afterNoteReferences: projected,
      ...(sourceMarkers ? { bodyMarkerTotals: { before: sourceMarkers.markers.length,
        after: documentNoteBodyMarkerCollection(block, runText(futureRuns), projected)?.markers.length ?? 0 } } : {}),
    })
    block.runs = futureRuns
    transformDocumentCommentAnchorsForTextEdit(model, block.id, reference.startOffset, reference.endOffset, '', Date.now(), references)
    for (const ancestor of documentBlockAncestry(model, block.id) ?? []) delete ancestor.metadata.html
  }
  reconcileDocumentNotesAfterStructure(model, new Set(plan.removeBlockIds))
  return collapsedSelection(clampPoint(model, next.focus))
}
