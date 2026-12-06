import type { ShapeRenderInput } from '../../domain/sheet-shapes.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { drawingMLEffectFills } from './drawingml-effect-model'

export const sheetShapeMediaKey = (resource: SheetImageResource): string => `${resource.id}\0${resource.source}`
export function sheetShapePictureResources(shapes: readonly ShapeRenderInput[]): SheetImageResource[] {
  const resources = new Map<string, SheetImageResource>()
  const collect = (shape: ShapeRenderInput['shapeData']) => {
    for (const fill of [shape?.fill, shape?.stroke?.fill, ...shape?.pathStrokes?.map(stroke => stroke.fill) ?? [],
      shape?.text?.fill, shape?.text?.stroke?.fill, ...shape?.text?.runs?.flatMap(run => [run.fill, run.stroke?.fill]) ?? [],
      ...drawingMLEffectFills(shape?.effects?.graph), ...shape?.effects?.list?.flatMap(effect => drawingMLEffectFills(effect)) ?? [],
      ...drawingMLEffectFills(shape?.text?.effects?.graph), ...shape?.text?.effects?.list?.flatMap(effect => drawingMLEffectFills(effect)) ?? []]) if (fill?.picture) resources.set(sheetShapeMediaKey(fill.picture.resource), fill.picture.resource)
    for (const child of Object.values(shape?.smartArt?.presentationShapes ?? {})) collect(child.data)
  }
  for (const shape of shapes) collect(shape.shapeData)
  return [...resources.values()]
}
