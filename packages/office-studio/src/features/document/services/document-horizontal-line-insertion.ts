import type { DocumentModel } from '../../../domain/model'
import { createParagraph, documentBlockAncestry, findDocumentBlockContainer, collapsedSelection, textTargets, type DocumentSelection } from '../model/document-model'
import { isDocumentTextBlock } from '../model/document-structural-blocks'
import { DOCUMENT_HORIZONTAL_LINE_BORDER } from '../model/document-horizontal-line'
import { assertDocumentPermission, permissionTargetsForBlock, type DocumentPermissionContext } from '../permissions/document-permissions'

/** A structural gap inserts beside its owner; it never splits a table or the owner's last paragraph. */
export function insertDocumentHorizontalLineAfter(model: DocumentModel, afterBlockId: string,
  context: DocumentPermissionContext): DocumentSelection {
  if (typeof afterBlockId !== 'string' || !afterBlockId.trim() || afterBlockId.length > 4096) throw new RangeError('分隔线插入位置无效。')
  const container = findDocumentBlockContainer(model, afterBlockId), index = container?.findIndex(block => block.id === afterBlockId) ?? -1
  if (!container || index < 0) throw new RangeError('分隔线插入位置已不存在。')
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForBlock(model, afterBlockId))
  const divider = createParagraph()
  divider.type = 'divider'; divider.runs = []
  divider.style = { ...divider.style, spaceAfter: 10 * 4 / 3 }
  divider.metadata.documentDividerBorder = { ...DOCUMENT_HORIZONTAL_LINE_BORDER }
  const next = container[index + 1]
  // Reuse the right paragraph at an existing gap. An ending/structural gap needs its own input paragraph.
  const input = next && isDocumentTextBlock(next) ? next : createParagraph()
  container.splice(index + 1, 0, divider, ...(input === next ? [] : [input]))
  for (const ancestor of documentBlockAncestry(model, afterBlockId) ?? []) delete ancestor.metadata.html
  const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === input.id)
  if (!target) throw new RangeError('分隔线下方缺少可编辑位置。')
  return collapsedSelection({ ...target, offset: 0 })
}
