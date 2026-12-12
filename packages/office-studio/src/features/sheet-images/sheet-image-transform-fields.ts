import type { SheetImageEditorDraft } from './sheet-image-editor-state.ts'
import { sheetImageAnchorAt, sheetImageMajorBounds, sheetImageProjectAnchor } from './sheet-image-placement.ts'
import { sheetImageIndex, sheetImageNumber } from './sheet-image-model.ts'

export const SHEET_IMAGE_FIELD_LIMITS = { minSize: 20, rotationMin: -360, rotationMax: 360, precision: 1 } as const

/** Display coordinates describe the unrotated rectangle. Markers use its nearest major axis. */
export function sheetImageDraftMarkers(draft: SheetImageEditorDraft) {
  if (!draft.axes) return
  const major = sheetImageMajorBounds(draft, draft.rotation)
  const marker = sheetImageAnchorAt(draft.axes, major.left, major.top)
  draft.row = marker.row + 1; draft.column = marker.column + 1
  draft.offsetX = marker.offsetX; draft.offsetY = marker.offsetY
}
export function sheetImageDraftPosition(draft: SheetImageEditorDraft) {
  if (!draft.axes) return
  const origin = sheetImageProjectAnchor(draft.axes, {
    row: sheetImageIndex(draft.row - 1, 'row'), column: sheetImageIndex(draft.column - 1, 'column'),
    offsetX: sheetImageNumber(draft.offsetX, '水平偏移', -Number.MAX_SAFE_INTEGER),
    offsetY: sheetImageNumber(draft.offsetY, '垂直偏移', -Number.MAX_SAFE_INTEGER),
  })
  const major = sheetImageMajorBounds({ left: 0, top: 0, width: draft.width, height: draft.height }, draft.rotation)
  draft.left = origin.left - major.left; draft.top = origin.top - major.top
}
function maximum(draft: SheetImageEditorDraft, axis: 'width' | 'height') {
  if (!draft.axes) return 100_000
  const horizontal = axis === 'width', index = horizontal ? draft.axes.columns : draft.axes.rows
  return Math.min(100_000, Math.max(SHEET_IMAGE_FIELD_LIMITS.minSize, index.offset(index.count) - (horizontal ? draft.left : draft.top)))
}
export function changeSheetImageDimension(draft: SheetImageEditorDraft, axis: 'width' | 'height', input: unknown) {
  if (input == null || input === draft[axis]) return
  const min = SHEET_IMAGE_FIELD_LIMITS.minSize, other = axis === 'width' ? 'height' : 'width'
  const size = Math.max(min, Math.min(maximum(draft, axis), sheetImageNumber(input, '图片尺寸', -Number.MAX_SAFE_INTEGER)))
  if (draft.keepRatio) {
    const paired = Math.max(min, size / draft[axis] * draft[other])
    if (!Number.isFinite(paired) || paired > maximum(draft, other)) throw new RangeError('锁定比例后的图片超出工作表范围。')
    draft[other] = paired
  }
  draft[axis] = size
  draft.ratio = draft.width / draft.height
  sheetImageDraftMarkers(draft)
}
export function changeSheetImageCoordinate(draft: SheetImageEditorDraft, axis: 'left' | 'top' | 'rotation', input: unknown) {
  if (input == null || input === draft[axis]) return
  const coordinate = sheetImageNumber(input, '图片位置或角度', -Number.MAX_SAFE_INTEGER)
  if (axis === 'rotation') draft.rotation = Math.min(SHEET_IMAGE_FIELD_LIMITS.rotationMax, Math.max(SHEET_IMAGE_FIELD_LIMITS.rotationMin, coordinate))
  else {
    const index = axis === 'left' ? draft.axes?.columns : draft.axes?.rows, extent = axis === 'left' ? draft.width : draft.height
    const end = index?.offset(index.count), value = Math.max(0, coordinate)
    draft[axis] = end !== undefined && end - value < SHEET_IMAGE_FIELD_LIMITS.minSize ? Math.max(0, end - extent) : value
  }
  sheetImageDraftMarkers(draft)
}
