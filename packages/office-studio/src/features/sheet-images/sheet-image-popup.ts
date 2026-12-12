import type { SheetFloatingImage } from '../../domain/sheet-images.ts'
import type { SheetImagePaneLayout } from './sheet-image-layout.ts'
import { normalizeSheetFloatingImage } from './sheet-image-model.ts'
import { patchSheetFloatingImage, sheetImageFrame, sheetImageWithFrame, type SheetImageAxes } from './sheet-image-placement.ts'

export const SHEET_IMAGE_POPUP_ACTIONS = [
  { key: 'edit', label: '编辑' }, { key: 'remove', label: '删除' }, { key: 'crop', label: '裁剪' },
  { key: 'flipH', label: '水平翻转' }, { key: 'flipV', label: '垂直翻转' }, { key: 'reset', label: '重置大小' },
] as const

export function flipSheetFloatingImage(image: SheetFloatingImage, flipH: boolean, flipV: boolean): SheetFloatingImage {
  if (image.visible === false || image.selectable === false) throw new Error('图片不可操作。')
  if (!flipH && !flipV) return image
  return normalizeSheetFloatingImage({ ...image, ...(flipH ? { flipX: !image.flipX } : {}), ...(flipV ? { flipY: !image.flipY } : {}) })
}

/** Reset native pixel dimensions and orientation without scaling the previous crop or changing anchor mode. */
export function resetSheetFloatingImageSize(image: SheetFloatingImage, axes: SheetImageAxes): SheetFloatingImage {
  if (image.visible === false || image.selectable === false) throw new Error('图片不可操作。')
  const frame = sheetImageFrame(image, axes), { width, height } = image.resource
  if (frame.width <= 0 || frame.height <= 0) throw new RangeError('隐藏行列中的图片无法重置大小。')
  if (!image.crop && !image.rotation && frame.width === width && frame.height === height) return image
  const base = { ...image }
  delete base.crop
  const upright = patchSheetFloatingImage(base, { rotation: 0 }, axes)
  return sheetImageWithFrame(upright, { left: frame.left, top: frame.top, width, height }, axes)
}

interface PopupBoundary { width: number; height: number; insetX: number; insetY: number }
/** Use the visible parts of a single image across frozen panes, in viewport CSS pixels. */
export function sheetImagePopupPosition(layouts: readonly Pick<SheetImagePaneLayout, 'bounds' | 'clip'>[], boundary: PopupBoundary,
  size: { width: number; height: number }, rtl: boolean) {
  let x = Infinity, y = Infinity, right = -Infinity, bottom = -Infinity
  for (const { bounds, clip } of layouts) {
    const left = Math.max(bounds.x, clip.x), top = Math.max(bounds.y, clip.y)
    const endX = Math.min(bounds.x + bounds.width, clip.x + clip.width), endY = Math.min(bounds.y + bounds.height, clip.y + clip.height)
    if (left >= endX || top >= endY) continue
    x = Math.min(x, left); y = Math.min(y, top); right = Math.max(right, endX); bottom = Math.max(bottom, endY)
  }
  if (!Number.isFinite(x)) return
  const minX = boundary.insetX + 8, minY = boundary.insetY + 8
  const maxX = boundary.width - size.width - 8, maxY = boundary.height - size.height - 8
  if (maxX < minX || maxY < minY) return
  const left = rtl ? x - size.width - 2 : right + 2, top = y + size.height > boundary.height ? bottom - size.height : y
  return { left: Math.max(minX, Math.min(maxX, left)), top: Math.max(minY, Math.min(maxY, top)) }
}
