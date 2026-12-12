import type { SheetDrawingAnchorType, SheetFloatingImage, SheetImagePlacementInput } from '../../domain/sheet-images.ts'
import { applySheetImagePlacement, sheetImageFrame, type SheetImageAxes } from './sheet-image-placement.ts'

export interface SheetImagePlacementUpdate { drawingId: string; placement: SheetImagePlacementInput }

/** Resolve the full ordered selection before doing any work on an individual image. */
export function sheetImageAnchorTargets(images: readonly SheetFloatingImage[], ids: readonly string[]) {
  if (!ids.length || ids.length > images.length || new Set(ids).size !== ids.length) throw new Error('图片选区无效，请重新选择。')
  const byId = new Map(images.map(image => [image.id, image]))
  return ids.map(id => {
    const image = byId.get(id)
    if (!image || image.visible === false || image.selectable === false) throw new Error('找不到可操作的目标图片。')
    return image
  })
}

export function sheetImageAnchorUpdates(targets: readonly SheetFloatingImage[], kind: SheetDrawingAnchorType, axes: SheetImageAxes): SheetImagePlacementUpdate[] {
  if (!['0', '1', '2'].includes(kind)) throw new Error('图片锚点类型无效。')
  return targets.map(image => {
    const bounds = sheetImageFrame(image, axes)
    if (!Object.values(bounds).every(Number.isFinite) || bounds.width <= 0 || bounds.height <= 0) throw new Error('选区包含没有可用尺寸的图片。')
    return { drawingId: image.id, placement: { kind, bounds } }
  })
}

export function applySheetImageAnchorUpdates(images: readonly SheetFloatingImage[], updates: readonly SheetImagePlacementUpdate[], axes: SheetImageAxes) {
  const targets = sheetImageAnchorTargets(images, updates.map(update => update.drawingId))
  return targets.map((target, index) => {
    const placement = updates[index]!.placement
    if ('bounds' in placement && placement.kind === (target.anchorType ?? '0')) {
      const frame = sheetImageFrame(target, axes), bounds = placement.bounds
      if (frame.left === bounds.left && frame.top === bounds.top && frame.width === bounds.width && frame.height === bounds.height) return target
    }
    return applySheetImagePlacement(target, placement, axes)
  })
}
