import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { collapsedSelection, createParagraph, documentBlockAncestry, findDocumentBlockContainer, textTargets,
  type DocumentPoint, type DocumentSelection } from '../model/document-model'
import { documentDefaultStyle } from '../model/document-default-style'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { deleteDocumentPublicRangePlan, mapDocumentPublicRangeSelection, type DocumentPublicRangeDeletePlan } from './document-public-range-mutation'
import { replaceSelectionText } from './document-text-replacement'
import { reconcileDocumentTableAnchors } from './document-table-anchors'

export interface DocumentPublicTextInsertAddress { point?: DocumentPoint; beforeBlockId?: string; afterBlockId?: string }
export interface DocumentPublicTextMutation {
  plan: DocumentPublicRangeDeletePlan
  insertion: DocumentPublicTextInsertAddress
  text: string
  paragraphIds: string[]
}

export function replaceDocumentPublicText(model: DocumentModel, selection: DocumentSelection, input: DocumentPublicTextMutation,
  context: DocumentPermissionContext): DocumentSelection {
  if (typeof input.text !== 'string' || /\r/.test(input.text) || !Array.isArray(input.paragraphIds)
    || input.paragraphIds.some(id => typeof id !== 'string' || !id.trim()) || input.paragraphIds.length !== input.text.split('\n').length - 1) throw new TypeError('公开文本插入的段落身份或换行无效。')
  const before = cloneModel(model), hasDeletion = input.plan.textRanges.length + input.plan.removeBlockIds.length + input.plan.merges.length + input.plan.emptyNotes.length > 0
  let next = hasDeletion ? deleteDocumentPublicRangePlan(model, input.plan, selection, context) : selection
  if (!input.text.length) return next
  const defaults = documentDefaultStyle(model), makeParagraph = (text: string, id?: string) => {
    const block = createParagraph(text, defaults.text); if (id) block.id = id
    block.style = { ...defaults.paragraph }; return block
  }
  if (input.insertion.point) {
    const original = collapsedSelection(input.insertion.point)
    const mapped = hasDeletion ? mapDocumentPublicRangeSelection(before, model, original, input.plan) : original
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, mapped))
    const prefixes = input.paragraphIds.map(id => makeParagraph('', id))
    return replaceSelectionText(model, mapped, input.text, undefined,
      prefixes.length ? { preserveEndParagraph: true, insertedParagraphs: prefixes } : {})
  }
  const beforeId = input.insertion.beforeBlockId, afterId = input.insertion.afterBlockId
  const ownerId = beforeId ?? afterId, container = ownerId ? findDocumentBlockContainer(model, ownerId) : model.blocks
  const at = ownerId ? container?.findIndex(block => block.id === ownerId) : 0
  if (!container || at === undefined || at < 0) {
    if (!hasDeletion) throw new RangeError('公开文本插入的结构来源不存在。')
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, next))
    return replaceSelectionText(model, next, input.text, undefined,
      input.paragraphIds.length ? { preserveEndParagraph: true, insertedParagraphs: input.paragraphIds.map(id => makeParagraph('', id)) } : {})
  }
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', ownerId ? permissionTargetsForBlock(model, ownerId) : [])
  const parts = input.text.split('\n'), blocks = input.paragraphIds.map((id, index) => makeParagraph(parts[index]!, id))
  const tail = parts.at(-1)!
  if (tail.length) {
    const paragraph = makeParagraph(tail); paragraph.metadata.univerBodyParagraphSource = { version: 1, terminated: false, paragraph: {} }; blocks.push(paragraph)
  }
  const source = cloneModel(model)
  container.splice(at + Number(!!afterId), 0, ...blocks)
  if (ownerId) for (const ancestor of documentBlockAncestry(model, ownerId) ?? []) delete ancestor.metadata.html
  const last = blocks.at(-1), target = last && textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === last.id)
  if (target) next = collapsedSelection({ ...target, offset: tail.length })
  reconcileDocumentTableAnchors(source, model, next)
  return next
}
