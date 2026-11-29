import type { WorkbookModel } from '../../domain/model.ts'
import { normalizeSheetShapes } from '../sheet-shapes/sheet-shape-model.ts'
import { sheetShapeDrawingGeometry } from '../sheet-shapes/sheet-shape-placement.ts'
import { sheetClipboardObjectAxes } from '../sheet-workbench/sheet-clipboard-object-geometry.ts'
import { shapeWithOfficeNativeGeometry } from './shape-native-export.ts'

/** A detached writer DTO: transient numeric paths never enter model/history or
 * public snapshots. The writer retains the original author behind its real
 * DrawingML/resource fingerprint. */
export function workbookWithOfficeShapeGeometry(workbook: WorkbookModel): WorkbookModel {
  return { ...workbook, sheets: workbook.sheets.map(sheet => {
    if (!sheet.shapes?.length) return sheet
    const shapes = normalizeSheetShapes(sheet.shapes, sheet.id), axes = sheetClipboardObjectAxes(workbook, sheet)
    return { ...sheet, shapes: shapes.map(shape => {
      const projected = { ...shape, geometry: sheetShapeDrawingGeometry(shape, axes) }
      // The current placement may resize an object without rewriting its
      // author's affine basis. Supply the effective frame to this export only.
      return shapeWithOfficeNativeGeometry(shape, projected)
    }) }
  }) }
}
