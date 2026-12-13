import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import type { SheetFloatingImage, SheetDrawingAnchorType } from '../../domain/sheet-images.ts'
import { applySheetImageAnchorUpdates, sheetImageAnchorTargets, sheetImageAnchorUpdates } from './sheet-image-anchor-selection.ts'
import { sheetImageNumber } from './sheet-image-model.ts'
import { patchSheetFloatingImage, type SheetFloatingImagePatch, type SheetImageAxes } from './sheet-image-placement.ts'
import { alignSheetImageSelection, type SheetImageAlignType } from './sheet-image-selection.ts'

export interface SheetImagePanelSelectionChanges {
  anchorType?: SheetDrawingAnchorType
  alignType?: SheetImageAlignType
  opacity?: number
  transform?: Pick<SheetFloatingImagePatch, 'anchor' | 'absolutePosition' | 'size' | 'rotation' | 'keepRatio'>
}

/** Selection order determines the opacity target. Placement is projected from the aligned frames. */
export function sheetImagePanelSelectionChanges(images: readonly SheetFloatingImage[], ids: readonly string[], axes: SheetImageAxes,
  changes: SheetImagePanelSelectionChanges) {
  if (ids.length < 2) throw new Error('图片多选已失效。')
  return sheetImagePanelChanges(images, ids, axes, changes)
}

export function sheetImagePanelChanges(images: readonly SheetFloatingImage[], ids: readonly string[], axes: SheetImageAxes,
  changes: SheetImagePanelSelectionChanges) {
  const targets = sheetImageAnchorTargets(images, ids)
  if (changes.transform) {
    if (targets.length !== 1 || changes.alignType !== undefined || changes.anchorType !== undefined || changes.opacity !== undefined
      || Object.keys(changes.transform).some(key => !['anchor', 'absolutePosition', 'size', 'rotation', 'keepRatio'].includes(key))) {
      throw new Error('图片变换仅支持单张图片的几何属性。')
    }
    const image = targets[0]!, next = patchSheetFloatingImage(image, changes.transform, axes)
    return { changed: equivalentModelData(image, next) ? [] : [next], placements: undefined, alignType: undefined }
  }
  if (targets.length === 1 && changes.alignType && changes.alignType !== '0') throw new Error('对齐需要多张图片。')
  const align = changes.alignType && changes.alignType !== '0' ? changes.alignType : undefined
  const aligned = align ? alignSheetImageSelection(targets, axes, align) : targets
  const placements = changes.anchorType === undefined ? undefined : sheetImageAnchorUpdates(aligned, changes.anchorType, axes)
  const updated = placements ? applySheetImageAnchorUpdates(aligned, placements, axes) : [...aligned]
  const opacityChanged = changes.opacity !== undefined && changes.opacity !== updated[0]!.opacity
  if (opacityChanged) updated[0] = { ...updated[0]!, opacity: sheetImageNumber(changes.opacity, '图片不透明度', 0, 1) }
  const changed = updated.filter((image, index) => image !== targets[index] && !equivalentModelData(image, targets[index]))
  return { changed, placements: !align && !opacityChanged ? placements : undefined,
    alignType: !placements && !opacityChanged ? align : undefined }
}
