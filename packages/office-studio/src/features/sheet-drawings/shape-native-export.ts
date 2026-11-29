import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import { prepareSheetShapeNativeGeometry } from '../sheet-shapes/sheet-shape-native.ts'
import { sheetSmartArtPresentationShapes } from '../sheet-shapes/sheet-smart-art-presentation.ts'
import { prepareSheetSmartArtForOffice } from '../sheet-shapes/sheet-smart-art-office.ts'

export type NativeShapeRenderInput<T extends ShapeRenderInput = ShapeRenderInput> = T & ReturnType<typeof prepareSheetShapeNativeGeometry> & {
  officeShapeUnmapped?: string[]; officeSmartArtShapes?: NativeShapeRenderInput[]
}
/** One pure geometry/cache preparation for both hosts. Placement belongs to
 * the caller; this adapter never manufactures a worksheet or document ID. */
export function shapeWithOfficeNativeGeometry<T extends ShapeRenderInput>(shape: T, projected: ShapeRenderInput = shape): NativeShapeRenderInput<T> {
  if (shape.shapeData?.smartArt) shape = { ...shape, shapeData: { ...shape.shapeData, smartArt: prepareSheetSmartArtForOffice(shape.shapeData.smartArt) } }
  if (projected.shapeData?.smartArt) projected = { ...projected, shapeData: { ...projected.shapeData, smartArt: prepareSheetSmartArtForOffice(projected.shapeData.smartArt) } }
  const { officeShapeDiagnostics, ...native } = prepareSheetShapeNativeGeometry(projected)
  return { ...shape, ...native, officeShapeTransform: native.officeShapeTransform ?? projected.geometry,
    ...(officeShapeDiagnostics?.length ? { officeShapeUnmapped: officeShapeDiagnostics.map(item => item.code) } : {}),
    ...(projected.shapeData?.smartArt ? { officeSmartArtShapes: sheetSmartArtPresentationShapes(projected).map(child => shapeWithOfficeNativeGeometry(child)) } : {}) }
}
