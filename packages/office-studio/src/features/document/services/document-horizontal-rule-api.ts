import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { createParagraph, findDocumentBlock, findDocumentBlockContainer, collapsedSelection, textTargets, type DocumentPoint, type DocumentSelection } from '../model/document-model'
import { documentDefaultStyle } from '../model/document-default-style'
import { documentParagraphBorderValue, type DocumentParagraphBorderValue } from '../model/document-horizontal-line'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { replaceSelectionText } from './document-text-replacement'
import { reconcileDocumentTableAnchors } from './document-table-anchors'

export interface DocumentHorizontalRuleInsert {
  paragraphId: string
  border: DocumentParagraphBorderValue
  at?: DocumentPoint
  beforeBlockId?: string
  afterBlockId?: string
}

/** Fixed facade insertion adds one authored CR with borderBottom. In the middle
 * of text its prefix gains the new ID, while the existing CR remains on the right. */
export function insertDocumentPublicHorizontalRule(model: DocumentModel, input: DocumentHorizontalRuleInsert,
  context: DocumentPermissionContext): DocumentSelection {
  documentParagraphBorderValue(input.border)
  if (!input.border || !input.paragraphId?.trim() || findDocumentBlock(model, input.paragraphId)
    || Number(!!input.at) + Number(!!input.beforeBlockId) + Number(!!input.afterBlockId) > 1) throw new TypeError('公开水平线插入目标无效。')
  const defaults = documentDefaultStyle(model), prefix = createParagraph('', defaults.text)
  prefix.id = input.paragraphId; prefix.style = { ...defaults.paragraph }
  prefix.metadata.documentPublicHorizontalRule = true
  prefix.metadata.univerBodyParagraphSource = { version: 1, paragraph: { paragraphId: prefix.id, paragraphStyle: { borderBottom: cloneModel(input.border) } } }
  if (input.at) {
    const selection = collapsedSelection(input.at)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForSelection(model, selection))
    return replaceSelectionText(model, selection, '\n', undefined, { preserveEndParagraph: true, insertedParagraph: prefix })
  }
  const ownerId = input.beforeBlockId ?? input.afterBlockId, container = ownerId ? findDocumentBlockContainer(model, ownerId) : model.blocks
  const at = ownerId ? container?.findIndex(block => block.id === ownerId) : 0
  if (!container || at === undefined || at < 0) throw new RangeError('水平线插入结构位置不存在。')
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', ownerId ? permissionTargetsForBlock(model, ownerId) : [])
  const before = cloneModel(model)
  container.splice(at + Number(!!input.afterBlockId), 0, prefix)
  const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === prefix.id)!
  const selection = collapsedSelection({ ...target, offset: 0 })
  reconcileDocumentTableAnchors(before, model, selection)
  return selection
}
