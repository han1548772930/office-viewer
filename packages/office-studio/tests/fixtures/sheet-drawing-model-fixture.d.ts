import type { WorkbookModel } from '../../src/domain/model.ts'
import type { DrawingAffineGeometry } from '../../src/domain/drawing-affine.ts'
import type { SheetDrawingKind } from '../../src/domain/sheet-drawings.ts'

export function drawingRef<K extends SheetDrawingKind>(kind: K, id: string): { kind: K; id: string }
export function drawingFrame(left: number, top: number, width: number, height: number): DrawingAffineGeometry
export function sheetDrawingWorkbook(options?: { id?: string; slicer?: boolean }): WorkbookModel & {
  id: string
  charts: NonNullable<WorkbookModel['charts']>
}
