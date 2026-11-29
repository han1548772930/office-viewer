import type { WorkbookModel } from '../../domain/model.ts'
import { normalizeSheetShapes } from '../sheet-shapes/sheet-shape-model.ts'
import { sheetShapeDrawingGeometry } from '../sheet-shapes/sheet-shape-placement.ts'
import { sheetClipboardObjectAxes } from '../sheet-workbench/sheet-clipboard-object-geometry.ts'
import { shapeWithOfficeNativeGeometry } from './shape-native-export.ts'
import { sheetImageDrawingGeometry } from '../sheet-images/sheet-image-placement.ts'
import { normalizeSheetFloatingImage } from '../sheet-images/sheet-image-model.ts'
import { drawingAffineFromFrame, drawingAffineFrame, multiplyDrawingAffine } from '../../domain/drawing-affine.ts'

/** A detached writer DTO: transient numeric paths never enter model/history or
 * public snapshots. The writer retains the original author behind its real
 * DrawingML/resource fingerprint. */
export function workbookWithOfficeShapeGeometry(workbook: WorkbookModel): WorkbookModel {
  return { ...workbook, sheets: workbook.sheets.map(sheet => {
    if (!sheet.shapes?.length && !sheet.images?.length) return sheet
    const shapes = normalizeSheetShapes(sheet.shapes ?? [], sheet.id), axes = sheetClipboardObjectAxes(workbook, sheet)
    return { ...sheet, ...(sheet.images?.length ? { images: sheet.images.map(value => {
      const image = normalizeSheetFloatingImage(value), geometry = sheetImageDrawingGeometry(image, axes)
      const frame = image.drawingGeometry ? geometry : drawingAffineFromFrame(drawingAffineFrame(geometry), image.rotation ?? 0)
      const projected = image.drawingGeometry ? frame : { ...frame, matrix: multiplyDrawingAffine(frame.matrix,
        { a: image.flipX ? -1 : 1, b: 0, c: 0, d: image.flipY ? -1 : 1, e: image.flipX ? frame.width : 0, f: image.flipY ? frame.height : 0 }) }
      return { ...image, officeImageGeometry: projected }
    }) } : {}), shapes: shapes.map(shape => {
      const projected = { ...shape, geometry: sheetShapeDrawingGeometry(shape, axes) }
      // The current placement may resize an object without rewriting its
      // author's affine basis. Supply the effective frame to this export only.
      return shapeWithOfficeNativeGeometry(shape, projected)
    }) }
  }) }
}
