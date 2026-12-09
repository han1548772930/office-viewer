/**
 * Copyright 2023-present DreamNum Co., Ltd.
 * Licensed under the Apache License, Version 2.0.
 * Source and full license: third_party/univer-transformer/NOTICE and LICENSE.
 * Adapted from fixed Univer 6a0969cc scene.transformer.ts.
 */
import { drawingAffineFrame, drawingAffinePoint, invertDrawingAffine } from '../../domain/drawing-affine.ts'
import type { SheetDrawingAffineGeometry } from '../../domain/sheet-drawings.ts'
import { sheetDrawingGestureFrame, type SheetDrawingHandle } from './sheet-drawing-viewport.ts'

/** Pointer-only defaults from fixed scene.transformer.ts: single-object
 * corners keep ratio, groups and middle grips resize freely, minimum20 is
 * in worksheet model pixels after retained scale, before viewport zoom.
 * Public geometry helpers retain their accepted free/Shift/Alt contracts. */
export function sheetDrawingPointerFrame(frame: SheetDrawingAffineGeometry, start: { x: number; y: number }, point: { x: number; y: number },
  handle?: SheetDrawingHandle, options: { shiftKey?: boolean; altKey?: boolean; keepRatio?: boolean; group?: boolean; strictRatio?: boolean } = {}): SheetDrawingAffineGeometry {
  if (Math.hypot(point.x - start.x, point.y - start.y) < 1e-9) return frame
  if (!handle || handle === 'rotate') return sheetDrawingGestureFrame(frame, start, point, handle, options)
  const lengths = drawingAffineFrame(frame), corner = handle.length === 2,
    defaultRatio = corner && !options.group && options.keepRatio !== false,
    minimumSize = { width: frame.width * Math.min(20, lengths.width) / lengths.width, height: frame.height * Math.min(20, lengths.height) / lengths.height }
  let adjusted = point
  if (defaultRatio && !options.shiftKey && !options.strictRatio) {
    // Retain _fixMoveLtRb / _fixMoveLbRt selection of the driving axis.
    // It is not equivalent to choosing the largest absolute delta for NW.
    const inverse = invertDrawingAffine(frame.matrix), first = drawingAffinePoint(inverse, start.x, start.y), last = drawingAffinePoint(inverse, point.x, point.y), ratio = frame.width / frame.height
    let dx = last.x - first.x, dy = last.y - first.y
    if (handle === 'nw' || handle === 'se') {
      if ((frame.width + dx) / (frame.height + dy) > ratio) dy = dx / ratio
      else dx = dy * ratio
    } else {
      if (Math.abs((frame.width - dx) / (frame.height + dy)) > ratio) dy = -dx / ratio
      else dx = -dy * ratio
    }
    adjusted = drawingAffinePoint(frame.matrix, first.x + dx, first.y + dy)
    const scale = Math.max(minimumSize.width / frame.width, minimumSize.height / frame.height)
    minimumSize.width = frame.width * scale; minimumSize.height = frame.height * scale
  }
  return sheetDrawingGestureFrame(frame, start, adjusted, handle, { altKey: options.altKey, shiftKey: !!(options.shiftKey || options.strictRatio), minimumSize })
}
