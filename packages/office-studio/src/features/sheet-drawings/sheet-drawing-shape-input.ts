import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { SpreadsheetSheet } from '../../domain/model.ts'
import { normalizeSheetShapes, SheetShapeError } from '../sheet-shapes/sheet-shape-model.ts'

/** Check the collection property itself before any spread/JSON clone can invoke
 * an accessor. The feature then validates every nested data descriptor. */
export function sheetShapesFromInput(source: object, sheetId: string): SheetDrawingShapeDTO[] | undefined {
  const property = Object.getOwnPropertyDescriptor(source, 'shapes')
  if (!property) return undefined
  if (!property.enumerable || !('value' in property)) throw new SheetShapeError('SHEET_SHAPE_INVALID', '工作表形状集合必须是普通数据字段。')
  if (property.value === undefined) return undefined
  return normalizeSheetShapes(property.value, sheetId)
}
export function workbookShapesFromInput(sheets: readonly SpreadsheetSheet[]): Array<SheetDrawingShapeDTO[] | undefined> {
  return sheets.map(sheet => sheetShapesFromInput(sheet, sheet.id))
}
