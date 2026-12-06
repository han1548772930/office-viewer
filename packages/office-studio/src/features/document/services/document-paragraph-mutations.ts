import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentDefaultStyle } from '../model/document-default-style'
import { collapsedSelection, createParagraph, documentBlockAncestry, findDocumentBlock, findDocumentBlockContainer,
  runText, textTargets, type DocumentSelection } from '../model/document-model'
import { isDocumentTextBlock } from '../model/document-structural-blocks'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentTextSelectionEditable } from './document-text-formatting'
import { reconcileDocumentTableAnchors } from './document-table-anchors'
import { replaceSelectionText } from './document-text-replacement'
import { numberingRecord } from '../model/document-numbering'
import { documentNeedsRevisionBoundaryJournal, noteDocumentRevisionBlockBoundaryEdit } from '../model/document-revisions'
import { documentRevisionParagraphBoundaries, documentRevisionParagraphBoundary } from '../model/document-revision-block-boundaries'

export type DocumentParagraphInsertion =
  | { placement: 'start' | 'end'; paragraphId?: undefined }
  | { placement: 'before' | 'after'; paragraphId: string }

/** A public task mutation authors only listType, retaining the direct bullet's
 * other properties and any still-inherited list identity or nesting level. */
export function updateDocumentTaskParagraphSource(block: DocumentBlock): void {
  const source = numberingRecord(block.metadata.univerBodyParagraphSource)
  const paragraph = numberingRecord(source.paragraph)
  if (!Object.keys(paragraph).length) return
  block.metadata.univerBodyParagraphSource = { ...source, paragraph: { ...paragraph,
    bullet: { ...numberingRecord(paragraph.bullet), listType: block.checklist?.checked ? 'CHECK_LIST_CHECKED' : 'CHECK_LIST' } } }
}

function selectionAt(model: DocumentModel, paragraphId: string, offset: number): DocumentSelection {
  const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === paragraphId)
  if (!target) throw new RangeError('段落插删后的可编辑位置不存在。')
  return collapsedSelection({ ...target, offset })
}

/** An independent paragraph insertion preserves every existing block/run ID.
 * Shared structural reconciliation retains fields, comments, notes and SDT locks. */
export function insertDocumentIndependentParagraph(model: DocumentModel, insertion: DocumentParagraphInsertion, text: string,
  context: DocumentPermissionContext): DocumentSelection {
  if (typeof text !== 'string' || !['start', 'end', 'before', 'after'].includes(insertion.placement)) throw new TypeError('独立段落插入参数无效。')
  const anchor = insertion.paragraphId && findDocumentBlock(model, insertion.paragraphId)
  if ((insertion.placement === 'before' || insertion.placement === 'after') && (!anchor || !isDocumentTextBlock(anchor))) throw new RangeError('独立段落插入的来源段落不存在。')
  const container = anchor ? findDocumentBlockContainer(model, anchor.id)! : model.blocks
  const position = anchor ? container.indexOf(anchor) + Number(insertion.placement === 'after')
    : insertion.placement === 'start' ? 0 : container.length
  const owner = anchor ?? container[position] ?? container[position - 1]
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', owner ? permissionTargetsForBlock(model, owner.id) : [])
  const before = cloneModel(model), defaults = documentDefaultStyle(model)
  const paragraphs = text.replace(/\r\n?/g, '\n').split('\n').map(text => {
    const paragraph = createParagraph(text, defaults.text)
    paragraph.style = { ...defaults.paragraph }
    return paragraph
  })
  container.splice(position, 0, ...paragraphs)
  if (anchor) for (const ancestor of documentBlockAncestry(model, anchor.id) ?? []) delete ancestor.metadata.html
  const selection = selectionAt(model, paragraphs[0]!.id, runText(paragraphs[0]!.runs).length)
  reconcileDocumentTableAnchors(before, model, selection)
  return selection
}

/** Removing a paragraph consumes its terminator. The final body CR/LF remains
 * protected, matching FDocument.deleteRange, and therefore retains that final ID. */
export function removeDocumentIndependentParagraph(model: DocumentModel, paragraphId: string, preserveTerminator: boolean,
  context: DocumentPermissionContext): DocumentSelection {
  if (typeof paragraphId !== 'string' || !paragraphId || typeof preserveTerminator !== 'boolean') throw new TypeError('独立段落删除参数无效。')
  const block = findDocumentBlock(model, paragraphId), container = findDocumentBlockContainer(model, paragraphId)
  if (!block || !container || !isDocumentTextBlock(block)) throw new Error(`Document paragraph with id ${paragraphId} not found`)
  const selection = selectionAt(model, paragraphId, 0), full = { anchor: selection.anchor,
    focus: { ...selection.focus, offset: runText(block.runs).length } }
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', [
    ...permissionTargetsForBlock(model, paragraphId), ...permissionTargetsForSelection(model, full),
  ])
  assertDocumentTextSelectionEditable(model, full)
  if (preserveTerminator) return replaceSelectionText(model, full, '')
  const before = cloneModel(model), position = container.indexOf(block)
  const boundary = documentNeedsRevisionBoundaryJournal(model) ? documentRevisionParagraphBoundaries([block]) : undefined
  const successor = container[position + 1]
  for (const ancestor of documentBlockAncestry(model, paragraphId) ?? []) delete ancestor.metadata.html
  container.splice(position, 1)
  if (!container.length) {
    const defaults = documentDefaultStyle(model), paragraph = createParagraph('', defaults.text)
    paragraph.style = { ...defaults.paragraph }; container.push(paragraph)
  }
  const targets = textTargets(model), adjacent = container[position] ?? container[position - 1]
  const fallback = adjacent && targets.find(target => (target.cellBlockId ?? target.blockId) === adjacent.id)
    || targets.find(target => before.blocks.some(block => block.id === target.blockId)) || targets[0]
  if (!fallback) throw new RangeError('段落删除必须保留可编辑位置。')
  const next = collapsedSelection({ ...fallback, offset: 0 })
  const destination = boundary && successor && documentRevisionParagraphBoundaries([successor])[0]
  if (boundary?.length && destination) noteDocumentRevisionBlockBoundaryEdit(model, { kind: 'remove', before: boundary, after: [destination],
    destination: documentRevisionParagraphBoundary(destination, 0, undefined, undefined, true) })
  reconcileDocumentTableAnchors(before, model, next)
  return next
}
