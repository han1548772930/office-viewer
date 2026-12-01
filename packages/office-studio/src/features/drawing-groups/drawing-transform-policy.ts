import { drawingAffineFrame } from '../../domain/drawing-affine'
import type { SheetDrawingAffineGeometry } from '../../domain/sheet-drawings'
import type { SheetDrawingHandle } from '../sheet-drawings/sheet-drawing-viewport'
import { SheetDrawingError, type SheetDrawingObject } from './drawing-group-types'

/** Displayed edge lengths include an owner's scale and shear, unlike its AABB. */
export function assertDrawingResizePolicy(object: SheetDrawingObject, before: SheetDrawingAffineGeometry, after: SheetDrawingAffineGeometry): void {
  if (!object.resizeBehavior || object.resizeBehavior === 'free') return
  const first = drawingAffineFrame(before), last = drawingAffineFrame(after)
  const equal = (a: number, b: number) => Math.abs(a - b) <= 1e-7 * Math.max(1, Math.abs(a), Math.abs(b))
  if (equal(first.width, last.width) && equal(first.height, last.height)) return
  if (object.resizeBehavior === 'disabled'
    || object.resizeBehavior === 'height-auto' && !equal(first.height, last.height)
    || object.resizeBehavior === 'aspect-ratio' && !equal(last.width / last.height, object.aspectRatio ?? first.width / first.height)) {
    throw new SheetDrawingError('not-transformable', '嵌入宿主的尺寸策略不允许此变换。', object.ref)
  }
}

export function drawingResizeHandleAllowed(objects: readonly SheetDrawingObject[], handle: SheetDrawingHandle): boolean {
  if (handle === 'rotate') return true
  return objects.every(object => object.resizeBehavior !== 'disabled'
    && (object.resizeBehavior !== 'height-auto' || handle === 'e' || handle === 'w'))
}
