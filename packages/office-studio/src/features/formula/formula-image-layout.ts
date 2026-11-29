import type { RenderRect } from '../../rendering/contracts.ts'
import type { FormulaPresentation } from './formula-types.ts'

export function formulaImageIntrinsicSize(source: CanvasImageSource, fallback: { width: number; height: number }): { width: number; height: number } {
  const image = source as { naturalWidth?: number; naturalHeight?: number; displayWidth?: number; displayHeight?: number; width?: number; height?: number }
  return { width: image.naturalWidth || image.displayWidth || image.width || fallback.width,
    height: image.naturalHeight || image.displayHeight || image.height || fallback.height }
}
/** IMAGE modes use actual decoded pixels. The editor/print pane owns clipping to the source cell. */
export function formulaCellImageRect(rect: RenderRect, intrinsic: { width: number; height: number },
  presentation?: Extract<FormulaPresentation, { kind: 'image' }>, zoom = 1): RenderRect {
  const availableWidth = Math.max(0, rect.width - 4 * zoom), availableHeight = Math.max(0, rect.height - 4 * zoom)
  let width = intrinsic.width * zoom, height = intrinsic.height * zoom
  if (!presentation || presentation.sizing === 0) {
    const scale = Math.min(availableWidth / width, availableHeight / height)
    width *= scale; height *= scale
  } else if (presentation.sizing === 1) { width = availableWidth; height = availableHeight }
  else if (presentation.sizing === 3) {
    if (presentation.width && presentation.height) { width = presentation.width * zoom; height = presentation.height * zoom }
    else if (presentation.width) { width = presentation.width * zoom; height = width * intrinsic.height / intrinsic.width }
    else if (presentation.height) { height = presentation.height * zoom; width = height * intrinsic.width / intrinsic.height }
  }
  return { x: rect.x + (rect.width - width) / 2, y: rect.y + (rect.height - height) / 2, width, height }
}
