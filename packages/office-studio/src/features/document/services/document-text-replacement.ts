import { DocBlockType, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { blockAtPoint, collapsedSelection, createParagraph, createRun, documentId, findDocumentBlock, documentBlockAncestry,
  findDocumentBlockContainer, orderedSelection, reconcileDocumentLatexBlockMarker, reconcileDocumentLegacyCodeSource,
  runText, runsForTarget, sameTarget, selectionCollapsed, tableForBlock, textTargets,
  type DocumentPoint, type DocumentRun, type DocumentSelection, type RunPatch, type TextTarget } from '../model/document-model'
import { documentRunStyleAt, splitDocumentRunRange, validateDocumentRunPatch } from '../model/document-run-range'
import { clearBlockNumbering, copyBlockNumbering } from '../model/document-numbering'
import { canTrackDocumentInlineRuns, documentNeedsRevisionBoundaryJournal, documentRevisionState, documentTracksWholeParagraphEdits,
  noteDocumentRevisionBlockBoundaryEdit, noteDocumentRevisionTextEdit } from '../model/document-revisions'
import { documentRevisionParagraphBoundaries, documentRevisionParagraphBoundary } from '../model/document-revision-block-boundaries'
import { documentSupportsParagraphRevisions, supportedRevisionParagraph, supportedRevisionParagraphSuccessor } from '../model/document-paragraph-revisions'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import { partitionDocumentContentControlNoteRuns } from '../model/content-control-note-boundary'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { documentTextFieldParagraphs, transformDocumentTextFieldsForBlockEdit, transformDocumentTextFieldsForBlockRangeEdit } from '../model/document-text-fields'
import { transformDocumentCommentAnchorsForBodyRangeEdit } from '../comments/document-comment-anchors'
import { transformContentControlsForBlockEdit, transformContentControlsForBodyRangeEdit, type ContentControlRangeEditOptions } from './content-controls'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { clearDocumentEmbeddedCarrier, documentEmbeddedTextInsertionPoint, documentEmbeddedTextSelection } from './document-embedded-edits'

function blockContainer(model: DocumentModel, point: TextTarget): DocumentBlock[] {
  const actual = findDocumentBlockContainer(model, point.cellBlockId ?? point.blockId)
  if (actual) return actual
  if (point.row == null) return model.blocks
  const block = findDocumentBlock(model, point.blockId)
  return block ? tableForBlock(block)?.rows[point.row]?.cells[point.col ?? 0]?.blocks ?? model.blocks : model.blocks
}
function pointForBlock(template: DocumentPoint, block: DocumentBlock, offset: number): DocumentPoint {
  return template.row == null ? { blockId: block.id, offset } : { ...template, cellBlockId: block.id, offset }
}
function targetsForSelection(model: DocumentModel, selection: DocumentSelection, includeEndBoundary: boolean): TextTarget[] {
  const { start, end } = orderedSelection(model, selection), targets = textTargets(model)
  const first = targets.findIndex(target => sameTarget(target, start)), last = targets.findIndex(target => sameTarget(target, end))
  if (first < 0 || last < first) return []
  return targets.slice(first, last + (!includeEndBoundary && last > first && end.offset === 0 ? 0 : 1))
}
function setEditingRuns(model: DocumentModel, target: TextTarget, runs: DocumentRun[], fallback: RunPatch): void {
  const block = blockAtPoint(model, target)
  if (!block) return
  block.runs = runs.length ? runs : [createRun('', fallback)]
  reconcileDocumentLegacyCodeSource(block)
  reconcileDocumentLatexBlockMarker(block)
  delete block.metadata.html
  if (target.row !== undefined) for (const ancestor of documentBlockAncestry(model, target.blockId) ?? []) delete ancestor.metadata.html
}

/** Shared in-place range mutation. Callers own the detached candidate and transaction. */
export interface DocumentTextReplacementOptions extends ContentControlRangeEditOptions {
  /** A cache refresh preserves the native field author and may update SDT cached text. */
  preserveFieldId?: string
  cacheUpdate?: boolean
  /** Revision text owns a side of independently generated note decorations. */
  sourceBodyMarkerCounts?: { start: number; end: number }
  /** Public stream paragraph IDs belong to the surviving CR, whereas local
   * keyboard merging keeps the left editor block. */
  preserveEndParagraph?: boolean
  /** An explicit section or column break still splits an empty list paragraph. */
  explicitFlowBreak?: boolean
  /** The CR inserted before a retained paragraph can carry its own identity
   * and border while the original CR and paragraph stay on the right. */
  insertedParagraph?: DocumentBlock
  insertedParagraphs?: DocumentBlock[]
}

export function replaceSelectionText(model: DocumentModel, selection: DocumentSelection, text: string, marks?: RunPatch, controlEdit: DocumentTextReplacementOptions = {}, insertedRuns?: readonly DocumentRun[]): DocumentSelection {
  if (selection.tableSelection) throw new RangeError('表格结构选区需要通过表格内容命令编辑')
  selection = documentEmbeddedTextSelection(model, selection)
  if (marks) validateDocumentRunPatch(marks)
  if (insertedRuns && (runText(insertedRuns) !== text || /[\r\n]/.test(text))) throw new TypeError('行内复制运行必须匹配无换行的替换文本。')
  if (!controlEdit.cacheUpdate) assertDocumentTextSelectionEditable(model, selection)
  const embeddedCaret = selectionCollapsed(selection) && blockAtPoint(model, selection.focus)
  if (embeddedCaret && text && readOfficeEmbeddedDocBlock(embeddedCaret.metadata)) {
    const point = documentEmbeddedTextInsertionPoint(model, selection.focus)
    return replaceSelectionText(model, collapsedSelection(point), text, marks, controlEdit, insertedRuns)
  }
  const { start, end } = orderedSelection(model, selection)
  if (!text && sameTarget(start, end) && start.offset === end.offset
    && controlEdit.sourceNoteRanks?.start === controlEdit.sourceNoteRanks?.end
    && controlEdit.sourceBodyMarkerCounts?.start === controlEdit.sourceBodyMarkerCounts?.end
    && !insertedRuns?.some(run => run.metadata?.note || run.metadata?.noteReference)) return selection
  const startTargetId = start.cellBlockId ?? start.blockId
  const endTargetId = end.cellBlockId ?? end.blockId
  const sourceParagraphs = documentTextFieldParagraphs(model)
  const sourceStart = sourceParagraphs.find(paragraph => paragraph.block.id === startTargetId)
  const sourceEnd = sourceParagraphs.find(paragraph => paragraph.block.id === endTargetId)
  if (!sourceStart || !sourceEnd) throw new RangeError('正文编辑缺少文本段落。')
  const startRuns = runsForTarget(model, start), endRuns = runsForTarget(model, end)
  if (controlEdit.sourceNoteRanks && !sameTarget(start, end)) throw new RangeError('显式修订引用边界必须位于同一段落。')
  const split = controlEdit.sourceNoteRanks ? partitionDocumentContentControlNoteRuns(startRuns, {
    startOffset: start.offset, endOffset: end.offset,
    startNoteReferenceCount: controlEdit.sourceNoteRanks.start, endNoteReferenceCount: controlEdit.sourceNoteRanks.end,
  }) : splitDocumentRunRange(startRuns, start.offset, sameTarget(start, end) ? end.offset : runText(startRuns).length)
  const before = split.before
  const after = sameTarget(start, end) ? split.after : end.offset === 0 ? [...endRuns] : splitDocumentRunRange(endRuns, 0, end.offset).after
  const startContainer = blockContainer(model, start)
  const endContainer = blockContainer(model, end)
  // Replacing a range inherits its first selected character. A caret still
  // inherits its left neighbor; otherwise typing after clear could revive the
  // unselected prefix's appearance at a run boundary.
  const inherited = { ...documentRunStyleAt(runsForTarget(model, start), start.offset, sameTarget(start, end) ? end.offset : start.offset + 1), ...marks }
  const startBlock = blockAtPoint(model, start)
  if (!startBlock) return selection
  const sourceMarkers = documentNoteBodyMarkerCollection(startBlock)
  let sourceBodyMarkerCounts: { start: number; end: number } | undefined
  if (sameTarget(start, end) && sourceMarkers) {
    const startCount = documentNoteBodyMarkerBoundaryCount(sourceMarkers.markers, start.offset, documentNoteReferenceOffsets(before).length,
      controlEdit.sourceBodyMarkerCounts?.start, true)
    const endCount = documentNoteBodyMarkerBoundaryCount(sourceMarkers.markers, end.offset,
      documentNoteReferenceOffsets(startRuns).length - documentNoteReferenceOffsets(after).length,
      controlEdit.sourceBodyMarkerCounts?.end, start.offset === end.offset)
    if (startCount > endCount) throw new RangeError('修订正文标记端点顺序相反。')
    sourceBodyMarkerCounts = { start: startCount, end: endCount }
  } else if (controlEdit.sourceBodyMarkerCounts && (!sameTarget(start, end)
    || controlEdit.sourceBodyMarkerCounts.start !== 0 || controlEdit.sourceBodyMarkerCounts.end !== 0)) {
    throw new RangeError('显式正文标记边界缺少同段落标记集合。')
  }
  // Structural revision journals retain a zero rank for paragraphs with no
  // body markers. That boundary is valid without a marker collection.
  // Replacing an object is an ownership edit even when its replacement text
  // happens to equal the old visible caption or object character.
  if (!sameTarget(start, end) || start.offset !== end.offset) for (const target of targetsForSelection(model, selection, true)) {
    const selected = blockAtPoint(model, target)
    if (selected && readOfficeEmbeddedDocBlock(selected.metadata)) clearDocumentEmbeddedCarrier(selected)
  }
  const normalizedText = text.replace(/\r\n?/g, '\n')
  const replacementRuns = insertedRuns ? [...insertedRuns] : undefined
  const projectedReferences = replacementRuns ? documentNoteReferenceOffsets([...before, ...replacementRuns, ...after]) : undefined
  if (!controlEdit.explicitFlowBreak && !controlEdit.insertedParagraph && !controlEdit.insertedParagraphs && normalizedText === '\n'
    && selectionCollapsed(selection) && ['bullet', 'numbered', 'checklist'].includes(startBlock.type) && !runText(runsForTarget(model, start)).length) {
    startBlock.type = 'paragraph'
    startBlock.level = 0
    delete startBlock.checklist
    clearBlockNumbering(startBlock)
    return collapsedSelection(start)
  }
  const paragraphs = normalizedText.split('\n')
  const revisionSource = documentNeedsRevisionBoundaryJournal(model) && startContainer === endContainer && (!sameTarget(start, end) || paragraphs.length > 1)
    ? documentRevisionParagraphBoundaries(startContainer.slice(startContainer.indexOf(startBlock), startContainer.indexOf(blockAtPoint(model, end)!) + 1)) : undefined
  const publishRevisionBoundaries = (outputs: readonly DocumentBlock[]) => {
    if (!revisionSource?.length) return
    const first = revisionSource.find(paragraph => paragraph.id === startTargetId)!, last = revisionSource.find(paragraph => paragraph.id === endTargetId)!
    noteDocumentRevisionBlockBoundaryEdit(model, { kind: 'range', before: revisionSource, after: documentRevisionParagraphBoundaries(outputs),
      start: documentRevisionParagraphBoundary(first, start.offset, documentNoteReferenceOffsets(before).length, sourceBodyMarkerCounts?.start, true),
      end: documentRevisionParagraphBoundary(last, end.offset, documentNoteReferenceOffsets(endRuns).length - documentNoteReferenceOffsets(after).length,
        sourceBodyMarkerCounts?.end, startTargetId === endTargetId && start.offset === end.offset),
    })
  }
  const publicParagraphs = controlEdit.insertedParagraphs ?? (controlEdit.insertedParagraph ? [controlEdit.insertedParagraph] : undefined)
  if (publicParagraphs && (publicParagraphs.length !== paragraphs.length - 1 || !sameTarget(start, end) || start.offset !== end.offset)) throw new TypeError('公开段落标记插入需要匹配换行数的折叠范围。')
  if (controlEdit.preserveEndParagraph && publicParagraphs?.length) {
    if (new Set(publicParagraphs.map(block => block.id)).size !== publicParagraphs.length || publicParagraphs.some(block => findDocumentBlock(model, block.id))) throw new RangeError('插入的公开段落身份已存在。')
    const sourceModel = cloneModel(model), sourceOffset = start.offset
    const right = { ...startBlock, metadata: { ...startBlock.metadata }, runs: [createRun(paragraphs.at(-1)!, inherited), ...after] }
    publicParagraphs.forEach((prefix, index) => {
      prefix.runs = [...(index === 0 ? before : []), createRun(paragraphs[index]!, inherited)]
      prefix.metadata = { ...prefix.metadata }; delete prefix.metadata.html
    })
    transformDocumentTextFieldsForBlockRangeEdit([startBlock], sourceOffset, sourceOffset, normalizedText, [...publicParagraphs, right], undefined, model)
    startBlock.runs = right.runs
    startBlock.metadata = { ...right.metadata }; delete startBlock.metadata.html
    startContainer.splice(startContainer.indexOf(startBlock), 0, ...publicParagraphs)
    transformContentControlsForBodyRangeEdit(model, sourceParagraphs, sourceStart.absoluteStart + sourceOffset,
      sourceStart.absoluteStart + sourceOffset, normalizedText.length, false, { ...controlEdit, sourceModel })
    transformDocumentCommentAnchorsForBodyRangeEdit(model, sourceParagraphs, documentTextFieldParagraphs(model),
      sourceStart.absoluteStart + sourceOffset, sourceStart.absoluteStart + sourceOffset, normalizedText)
    publishRevisionBoundaries([...publicParagraphs, startBlock])
    return controlEdit.insertedParagraph ? collapsedSelection(pointForBlock(start, publicParagraphs[0]!, sourceOffset))
      : collapsedSelection(pointForBlock(start, startBlock, paragraphs.at(-1)!.length))
  }
  let entireParagraphs = false
  if (!normalizedText && !controlEdit.cacheUpdate && start.offset === 0 && end.offset === 0 && startContainer === model.blocks
    && startContainer === endContainer && !sameTarget(start, end) && documentTracksWholeParagraphEdits(model) && documentSupportsParagraphRevisions(model)) {
    const retainedEnd = blockAtPoint(model, end), sourceIndex = startContainer.indexOf(startBlock)
    const retainedIndex = retainedEnd ? startContainer.indexOf(retainedEnd) : -1
    if (retainedIndex > sourceIndex && supportedRevisionParagraphSuccessor(retainedEnd)) {
      const state = documentRevisionState(model)
      const independentlyRevised = new Set([...(state.paragraphs ?? []).flatMap(change => change.kind === DocRevisionKind.Insertion ? [change.blockId] : []),
        ...(state.paragraphFormats ?? []).map(change => change.blockId), ...state.unresolved.flatMap(change => change.blockIds)])
      entireParagraphs = startContainer.slice(sourceIndex, retainedIndex).every(block => supportedRevisionParagraph(block) && !independentlyRevised.has(block.id))
    }
  }
  if ((controlEdit.preserveEndParagraph || entireParagraphs) && !normalizedText && !sameTarget(start, end) && startContainer === endContainer) {
    const endBlock = blockAtPoint(model, end)!
    const startIndex = startContainer.indexOf(startBlock), endIndex = startContainer.indexOf(endBlock)
    if (startIndex < 0 || endIndex <= startIndex) throw new RangeError('公开正文删除的段落顺序无效。')
    transformDocumentTextFieldsForBlockRangeEdit(startContainer.slice(startIndex, endIndex + 1), start.offset, end.offset, '', [endBlock], undefined, model)
    if (!entireParagraphs) setEditingRuns(model, end, [...before, ...after], inherited)
    startContainer.splice(startIndex, endIndex - startIndex)
    transformContentControlsForBodyRangeEdit(model, sourceParagraphs,
      sourceStart.absoluteStart + start.offset, sourceEnd.absoluteStart + end.offset, 0, false, controlEdit)
    transformDocumentCommentAnchorsForBodyRangeEdit(model, sourceParagraphs, documentTextFieldParagraphs(model),
      sourceStart.absoluteStart + start.offset, sourceEnd.absoluteStart + end.offset, '')
    if (entireParagraphs && revisionSource?.length) {
      const destination = documentRevisionParagraphBoundaries([endBlock])[0]!
      for (const paragraph of revisionSource.slice(0, -1)) noteDocumentRevisionBlockBoundaryEdit(model, {
        kind: 'remove', before: [{ ...paragraph, absoluteStart: 0 }], after: [destination],
        destination: documentRevisionParagraphBoundary(destination, 0, undefined, undefined, true),
      })
    } else publishRevisionBoundaries([endBlock])
    return collapsedSelection({ ...end, offset: start.offset })
  }
  const additions = paragraphs.slice(1).map((part, index) => {
    const paragraph = createParagraph(part, inherited)
    paragraph.style = { ...startBlock.style }
    if (['bullet', 'numbered', 'checklist', 'quote'].includes(startBlock.type)) {
      paragraph.type = startBlock.type
      paragraph.level = startBlock.level
      copyBlockNumbering(startBlock, paragraph)
      if (startBlock.type === DocBlockType.Checklist) paragraph.checklist = { listId: startBlock.checklist?.listId ?? documentId('checklist'), checked: false }
    }
    if (index === paragraphs.length - 2) paragraph.runs = [...paragraph.runs, ...after]
    return paragraph
  })
  if (startTargetId === endTargetId) {
    transformContentControlsForBlockEdit(model, startTargetId, start.offset, end.offset, normalizedText.length,
      additions.length ? {
        blockId: additions.at(-1)!.id,
        firstBreakOffset: start.offset + normalizedText.indexOf('\n'),
        lastParagraphOffset: start.offset + normalizedText.lastIndexOf('\n') + 1,
      } : undefined, controlEdit.cacheUpdate === true, projectedReferences ? { ...controlEdit, projectedNoteReferences: projectedReferences } : controlEdit)
  }

  if (startContainer !== endContainer) {
    const targets = targetsForSelection(model, selection, true)
    targets.forEach((target, index) => {
      const block = blockAtPoint(model, target)
      const sourceRuns = block?.runs, sourceBodyMarkers = block && documentNoteBodyMarkerCollection(block)
      if (block) {
        const future = index === 0 ? [...before, ...(replacementRuns ?? [createRun(normalizedText, inherited)])] : index === targets.length - 1 ? after : []
        const references = replacementRuns ? documentNoteReferenceOffsets(future) : undefined
        transformContentControlsForBlockEdit(model, block.id, index === 0 ? start.offset : 0,
          index === targets.length - 1 ? end.offset : runText(block.runs).length, index === 0 ? normalizedText.length : 0,
          undefined, controlEdit.cacheUpdate === true, { ...(index === 0 ? controlEdit : {}), ...(references ? { projectedNoteReferences: references } : {}) })
        if (index === 0) transformDocumentTextFieldsForBlockEdit(block, start.offset, runText(block.runs).length, normalizedText, controlEdit.preserveFieldId, model, references)
        else if (index === targets.length - 1) transformDocumentTextFieldsForBlockEdit(block, 0, end.offset, '', controlEdit.preserveFieldId, model, references)
        else transformDocumentTextFieldsForBlockEdit(block, 0, runText(block.runs).length, '', controlEdit.preserveFieldId, model, references)
      }
      const previousParagraphs = documentTextFieldParagraphs(model)
      const futureRuns = index === 0 ? [...before, ...(replacementRuns ?? [createRun(normalizedText, inherited)])] : index === targets.length - 1 ? after : []
      if (sourceRuns && block) {
        const from = index === 0 ? start.offset : 0, to = index === targets.length - 1 ? end.offset : runText(sourceRuns).length
        const futureReferences = documentNoteReferenceOffsets(futureRuns), references = documentNoteReferenceOffsets(sourceRuns)
        const startRank = index === 0 ? documentNoteReferenceOffsets(before).length : 0
        const endRank = index === targets.length - 1 ? references.length - documentNoteReferenceOffsets(after).length : references.length
        noteDocumentRevisionTextEdit(model, block.id, { start: from, end: to, text: index === 0 ? normalizedText : '',
          beforeRuns: sourceRuns, trackableInsertion: index === 0 && canTrackDocumentInlineRuns(replacementRuns ?? [createRun(normalizedText, inherited)]),
          sourceNoteRanks: { start: startRank, end: endRank }, afterNoteReferences: futureReferences,
          ...(sourceBodyMarkers ? { sourceBodyMarkerCounts: {
            start: documentNoteBodyMarkerBoundaryCount(sourceBodyMarkers.markers, from, startRank, undefined, true),
            end: documentNoteBodyMarkerBoundaryCount(sourceBodyMarkers.markers, to, endRank, undefined, from === to),
          }, bodyMarkerTotals: { before: sourceBodyMarkers.markers.length,
            after: documentNoteBodyMarkerCollection(block, runText(futureRuns), futureReferences)?.markers.length ?? 0 } } : {}),
        })
      }
      setEditingRuns(model, target, futureRuns, inherited)
      const paragraph = previousParagraphs.find(paragraph => paragraph.block.id === (target.cellBlockId ?? target.blockId))
      if (paragraph) transformDocumentCommentAnchorsForBodyRangeEdit(model, previousParagraphs, documentTextFieldParagraphs(model),
        paragraph.absoluteStart + (index === 0 ? start.offset : 0),
        paragraph.absoluteStart + (index === targets.length - 1 ? end.offset : paragraph.text.length),
        index === 0 ? normalizedText : '')
    })
    return collapsedSelection({ ...start, offset: start.offset + normalizedText.length })
  }

  const startIndex = startContainer.findIndex((block) => block.id === startBlock.id)
  const endBlock = blockAtPoint(model, end)
  const endIndex = startContainer.findIndex((block) => block.id === endBlock?.id)
  transformDocumentTextFieldsForBlockRangeEdit(startContainer.slice(startIndex, endIndex + 1), start.offset, end.offset, normalizedText, [startBlock, ...additions], controlEdit.preserveFieldId, model,
    projectedReferences ? [projectedReferences] : undefined, controlEdit.sourceNoteRanks, sourceBodyMarkerCounts)
  if (endIndex > startIndex) startContainer.splice(startIndex + 1, endIndex - startIndex)
  if (paragraphs.length === 1) {
    const inserted = replacementRuns ?? [createRun(normalizedText, inherited)]
    const futureRuns = [...before, ...inserted, ...after], futureReferences = documentNoteReferenceOffsets(futureRuns)
    if (startTargetId === endTargetId) noteDocumentRevisionTextEdit(model, startTargetId, {
      start: start.offset, end: end.offset, text: normalizedText,
      sourceNoteRanks: controlEdit.sourceNoteRanks ?? { start: documentNoteReferenceOffsets(before).length,
        end: documentNoteReferenceOffsets(startRuns).length - documentNoteReferenceOffsets(after).length },
      afterNoteReferences: futureReferences,
      sourceBodyMarkerCounts,
      ...(sourceMarkers ? { bodyMarkerTotals: { before: sourceMarkers.markers.length,
        after: documentNoteBodyMarkerCollection(startBlock, runText(futureRuns), futureReferences)?.markers.length ?? 0 } } : {}),
      ...(controlEdit.cacheUpdate ? {} : { beforeRuns: startRuns, trackableInsertion: canTrackDocumentInlineRuns(inserted) }),
    })
    setEditingRuns(model, start, futureRuns, inherited)
    if (startTargetId !== endTargetId) transformContentControlsForBodyRangeEdit(model, sourceParagraphs,
      sourceStart.absoluteStart + start.offset, sourceEnd.absoluteStart + end.offset, normalizedText.length, controlEdit.cacheUpdate === true, controlEdit)
    transformDocumentCommentAnchorsForBodyRangeEdit(model, sourceParagraphs, documentTextFieldParagraphs(model),
      sourceStart.absoluteStart + start.offset, sourceEnd.absoluteStart + end.offset, normalizedText)
    publishRevisionBoundaries([startBlock])
    return collapsedSelection({ ...start, offset: start.offset + normalizedText.length })
  }
  setEditingRuns(model, start, [...before, createRun(paragraphs[0], inherited)], inherited)
  startContainer.splice(startIndex + 1, 0, ...additions)
  if (startTargetId !== endTargetId) transformContentControlsForBodyRangeEdit(model, sourceParagraphs,
    sourceStart.absoluteStart + start.offset, sourceEnd.absoluteStart + end.offset, normalizedText.length, controlEdit.cacheUpdate === true, controlEdit)
  transformDocumentCommentAnchorsForBodyRangeEdit(model, sourceParagraphs, documentTextFieldParagraphs(model),
    sourceStart.absoluteStart + start.offset, sourceEnd.absoluteStart + end.offset, normalizedText)
  publishRevisionBoundaries([startBlock, ...additions])
  const last = additions.at(-1)!
  return collapsedSelection(pointForBlock(start, last, paragraphs.at(-1)!.length))
}

