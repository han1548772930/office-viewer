import type { SheetWatermarkModel } from '../../domain/sheet-watermark.ts'
import type { SheetShapeFill } from '../../domain/sheet-shapes.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { drawingMLEffectFills } from '../sheet-shapes/drawingml-effect-model'

export function sheetWatermarkPaintFills(model: SheetWatermarkModel): SheetShapeFill[] {
  const result: SheetShapeFill[] = [], config = model.config[model.type]
  if (config?.shape?.fill) result.push(config.shape.fill)
  if (config?.shape?.stroke?.fill) result.push(config.shape.stroke.fill)
  result.push(...drawingMLEffectFills(config?.shape?.effects?.graph), ...config?.shape?.effects?.list?.flatMap(effect => drawingMLEffectFills(effect)) ?? [])
  if (model.type === 'text') for (const paragraph of model.config.text?.richText?.paragraphs ?? []) for (const run of paragraph.runs) {
    if (run.paint?.fill) result.push(run.paint.fill)
    if (run.paint?.stroke?.fill) result.push(run.paint.stroke.fill)
    result.push(...drawingMLEffectFills(run.paint?.effects?.graph), ...run.paint?.effects?.list?.flatMap(effect => drawingMLEffectFills(effect)) ?? [])
  }
  return result
}
export function sheetWatermarkPaintResources(model: SheetWatermarkModel): SheetImageResource[] {
  const result = new Map<string, SheetImageResource>()
  for (const fill of sheetWatermarkPaintFills(model)) if (fill.picture) {
    const resource = fill.picture.resource, previous = result.get(resource.id)
    if (previous && JSON.stringify(previous) !== JSON.stringify(resource)) throw new TypeError('水印图片填充的同一资源 ID 指向不同来源。')
    result.set(resource.id, resource)
  }
  if (result.size > 1000) throw new RangeError('水印图片填充超过 1000 个资源。')
  return [...result.values()]
}
