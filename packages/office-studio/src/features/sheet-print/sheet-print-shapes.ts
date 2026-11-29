import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import { renderSheetShapeRaster, type SheetShapeRaster, type SheetShapeRasterOptions } from '../sheet-shapes/sheet-shape-renderer.ts'

/** Editor, range capture and print share the exact geometry/paint/text path. */
export function prepareSheetPrintShape(shape: SheetDrawingShapeDTO, maxWorkingBytes: number, options: Omit<SheetShapeRasterOptions, 'maxWorkingBytes'> = {}): SheetShapeRaster {
  return renderSheetShapeRaster(shape, { ...options, maxWorkingBytes })
}
