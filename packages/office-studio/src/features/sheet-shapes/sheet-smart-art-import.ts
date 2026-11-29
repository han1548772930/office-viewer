import type { SheetShapeData, SheetSmartArtData } from '../../domain/sheet-shapes.ts'
import { reflowSheetSmartArtProgram } from './sheet-smart-art-program-presentation.ts'
import { SheetShapeError } from './sheet-shape-model.ts'

export interface ImportedSmartArtProjection { kind: 'diagramml-program'; presentationShapeCount: number; algorithms: readonly string[]; visitedInstructions: number }
/** A native drawing cache is optional. Materialize the author program using the
 * same local evaluator as edits. Source resources/metadata remain untouched. */
export function materializeImportedSmartArtData(data: SheetSmartArtData): { data: SheetSmartArtData; projection?: ImportedSmartArtProjection } {
  if (data.presentationOrder.length || !Object.keys(data.nodes).length) return { data }
  const result = reflowSheetSmartArtProgram(data, false)
  if (!result || !result.data.presentationOrder.length) throw new SheetShapeError('SHEET_SHAPE_SMARTART_IMPORT', 'SmartArt没有绘图缓存，且布局程序未生成可呈现对象。')
  return { data: result.data, projection: { kind: 'diagramml-program', presentationShapeCount: result.data.presentationOrder.length, algorithms: result.trace.algorithms, visitedInstructions: result.trace.visited } }
}
export function materializeImportedSmartArt<T extends { shapeData?: SheetShapeData }>(shape: T): T {
  const smartArt = shape.shapeData?.smartArt; if (!smartArt) return shape
  const result = materializeImportedSmartArtData(smartArt)
  return result.projection ? { ...shape, shapeData: { ...shape.shapeData!, smartArt: result.data } } : shape
}
