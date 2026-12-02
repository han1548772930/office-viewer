import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { documentContentControlOwnedBlockIds, resolveDocumentContentControlBlocks } from '../model/content-control-block-range'
import { documentContentControlOwnedRowBlockIds, resolveDocumentContentControlTableRows } from '../model/content-control-table-rows'

/** A value/binding/repeating identity must never be copied into page fragments. */
export function documentWatermarkSingleNativeControl(control: DocumentContentControl): boolean {
  return !!control.dataBinding?.xpath || !!control.docPart || ['checkbox', 'date', 'dropDownList', 'comboBox', 'picture',
    'repeatingSection', 'repeatingSectionItem'].includes(control.type)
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
