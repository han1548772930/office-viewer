import type { SheetFloatingImage, SheetDrawingAnchorType } from '../../domain/sheet-images.ts'
import { applySheetImageAnchorUpdates, sheetImageAnchorTargets, sheetImageAnchorUpdates } from './sheet-image-anchor-selection.ts'
import { sheetImageNumber } from './sheet-image-model.ts'
import type { SheetImageAxes } from './sheet-image-placement.ts'
import { alignSheetImageSelection, type SheetImageAlignType } from './sheet-image-selection.ts'

export interface SheetImagePanelSelectionChanges {
  anchorType?: SheetDrawingAnchorType
  alignType?: SheetImageAlignType
  opacity?: number
}

/** Selection order determines the opacity target. Placement is projected from the aligned frames. */
export function sheetImagePanelSelectionChanges(images: readonly SheetFloatingImage[], ids: readonly string[], axes: SheetImageAxes,
  changes: SheetImagePanelSelectionChanges) {
  const targets = sheetImageAnchorTargets(images, ids)
  if (targets.length < 2) throw new Error('图片多选已失效。')
  const align = changes.alignType && changes.alignType !== '0' ? changes.alignType : undefined
  const aligned = align ? alignSheetImageSelection(targets, axes, align) : targets
  const placements = changes.anchorType === undefined ? undefined : sheetImageAnchorUpdates(aligned, changes.anchorType, axes)
  const updated = placements ? applySheetImageAnchorUpdates(aligned, placements, axes) : [...aligned]
  const opacityChanged = changes.opacity !== undefined && changes.opacity !== updated[0]!.opacity
  if (opacityChanged) updated[0] = { ...updated[0]!, opacity: sheetImageNumber(changes.opacity, '图片不透明度', 0, 1) }
  const changed = updated.filter((image, index) => image !== targets[index] && JSON.stringify(image) !== JSON.stringify(targets[index]))
  return { changed, placements: !align && !opacityChanged ? placements : undefined,
    alignType: !placements && !opacityChanged ? align : undefined }
}
