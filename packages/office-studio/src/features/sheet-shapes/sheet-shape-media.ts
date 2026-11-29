import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'

export const sheetShapeMediaKey = (resource: SheetImageResource): string => `${resource.id}\0${resource.source}`
export function sheetShapePictureResources(shapes: readonly ShapeRenderInput[]): SheetImageResource[] {
  const resources = new Map<string, SheetImageResource>()
  const collect = (shape: ShapeRenderInput['shapeData']) => {
    for (const fill of [shape?.fill, shape?.stroke?.fill, shape?.text?.fill, ...shape?.text?.runs?.map(run => run.fill) ?? []]) if (fill?.picture) resources.set(sheetShapeMediaKey(fill.picture.resource), fill.picture.resource)
    for (const child of Object.values(shape?.smartArt?.presentationShapes ?? {})) collect(child.data)
  }
  for (const shape of shapes) collect(shape.shapeData)
  return [...resources.values()]
}
