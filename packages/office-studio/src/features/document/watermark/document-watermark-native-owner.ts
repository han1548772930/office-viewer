import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentContentControl, DocumentModel } from '../../../domain/model'
import { documentContentControlOwnedBlockIds, resolveDocumentContentControlBlocks } from '../model/content-control-block-range'
import { documentContentControlOwnedRowBlockIds, resolveDocumentContentControlTableRows } from '../model/content-control-table-rows'
import { findDocumentBlock } from '../model/document-model'
import { documentBlockChildContainers } from '../model/document-structural-blocks'

/** A value/binding/repeating identity must never be copied into page fragments. */
export function documentWatermarkSingleNativeControl(control: DocumentContentControl): boolean {
  return control.dataBinding !== undefined || !!control.docPart || ['checkbox', 'date', 'dropDownList', 'comboBox', 'picture',
    'repeatingSection', 'repeatingSectionItem', 'docPartObj'].includes(control.type)
}

export function documentWatermarkSingleOwnerBlocks(model: DocumentModel): Set<string> {
  const blocks = new Set<string>()
  for (const control of model.contentControls ?? []) {
    if (!documentWatermarkSingleNativeControl(control)) continue
    if (control.blockRange) {
      for (const id of documentContentControlOwnedBlockIds(resolveDocumentContentControlBlocks(model, control.blockRange))) blocks.add(id)
    } else if (control.tableRowRange) {
      for (const id of documentContentControlOwnedRowBlockIds(resolveDocumentContentControlTableRows(model, control.tableRowRange))) blocks.add(id)
    } else blocks.add(control.blockId)
  }
  return blocks
}

/** A physical table cut also copies sibling cells, row wrappers, merged
 * owners and repeated headers. A source paragraph outside a bound control
 * therefore still needs the conditional carrier when that table owns one. */
export function documentWatermarkTableHasSingleOwner(model: DocumentModel, tableId: string,
  owners: ReadonlySet<string> = documentWatermarkSingleOwnerBlocks(model)): boolean {
  const table = findDocumentBlock(model, tableId)
  if (!table || table.type !== DocBlockType.Table) throw new RangeError('水印续页表格的当前来源已不存在。')
  const contains = (block: DocumentBlock, depth: number): boolean => {
    if (depth > 64) throw new RangeError('水印表格控件来源超过64层。')
    return owners.has(block.id) || documentBlockChildContainers(block).some(children =>
      children.some(child => contains(child, depth + 1)))
  }
  return contains(table, 0)
}
