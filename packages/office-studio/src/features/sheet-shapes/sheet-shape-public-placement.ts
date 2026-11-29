import type { DrawingAffineBounds } from '../../domain/drawing-affine.ts'
import { drawingAffineFromFrame } from '../../domain/drawing-affine.ts'
import type { SheetShapeMarker, SheetShapePlacement } from '../../domain/sheet-shapes.ts'
import type { SheetImageAxes } from '../sheet-images/sheet-image-placement.ts'
import { assertSheetShapeJson, SheetShapeError } from './sheet-shape-model.ts'
import { sheetShapePlacementFromGeometry } from './sheet-shape-placement.ts'

export type SheetShapePublicPlacement =
  | { kind: '0'; from: SheetShapeMarker; width: number; height: number }
  | { kind: '1'; from: SheetShapeMarker; to: SheetShapeMarker }
  | ({ kind: '2' } & DrawingAffineBounds)
export type SheetShapePublicPlacementInput = SheetShapePublicPlacement | SheetShapePlacement | { kind: '0' | '1' | '2' | SheetShapePlacement['kind']; bounds: DrawingAffineBounds }
export function sheetShapePlacementToPublic(placement: SheetShapePlacement): SheetShapePublicPlacement {
  if (placement.kind === 'none') return { ...placement, kind: '2' }
  if (placement.kind === 'both') return { ...placement, from: { ...placement.from }, to: { ...placement.to }, kind: '1' }
  return { ...placement, from: { ...placement.from }, kind: '0' }
}
export function sheetShapePlacementFromPublic(input: SheetShapePublicPlacementInput, axes: SheetImageAxes): SheetShapePlacement {
  assertSheetShapeJson(input)
  const kind = input.kind === '0' ? 'position' : input.kind === '1' ? 'both' : input.kind === '2' ? 'none' : input.kind
  if (!['position', 'both', 'none'].includes(kind)) throw new SheetShapeError('SHEET_SHAPE_PLACEMENT', '未知公开形状放置方式。')
  if ('bounds' in input) return sheetShapePlacementFromGeometry(drawingAffineFromFrame(input.bounds), kind, axes)
  // Exact marker and extent validation is shared with the ordinary patch path.
  if (input.kind === 'none' || input.kind === 'position' || input.kind === 'both') return structuredClone(input)
  if (input.kind === '0') return { kind: 'position', from: { ...input.from }, width: input.width, height: input.height }
  if (input.kind === '1') return { kind: 'both', from: { ...input.from }, to: { ...input.to } }
  return { kind: 'none', left: input.left, top: input.top, width: input.width, height: input.height }
}
