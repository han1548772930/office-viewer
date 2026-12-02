import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import { renderSheetShapeRaster, renderSheetShapeRasterAsync, type SheetShapeRaster, type SheetShapeRasterOptions } from '../sheet-shapes/sheet-shape-renderer.ts'
import { readOfficeOleOccurrence, type OfficeOleFile } from '../../domain/office-ole-attachment'
import { paintOfficeOleCanvas } from '../attachments/office-ole-canvas'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout'
import { SheetShapeError } from '../sheet-shapes/sheet-shape-model'

export async function prepareSheetPrintShapeAsync(shape: SheetDrawingShapeDTO, maxWorkingBytes: number,
  options: Omit<SheetShapeRasterOptions, 'maxWorkingBytes'> & { oleFile?: OfficeOleFile } = {}): Promise<SheetShapeRaster> {
  if (readOfficeOleOccurrence(shape.metadata)) return prepareSheetPrintShape(shape, maxWorkingBytes, options)
  const { oleFile: _oleFile, ...rasterOptions } = options
  return renderSheetShapeRasterAsync(shape, { ...rasterOptions, maxWorkingBytes })
}

/** Editor, range capture and print share the exact geometry/paint/text path. */
export function prepareSheetPrintShape(shape: SheetDrawingShapeDTO, maxWorkingBytes: number,
  options: Omit<SheetShapeRasterOptions, 'maxWorkingBytes'> & { oleFile?: OfficeOleFile } = {}): SheetShapeRaster {
  const occurrence = readOfficeOleOccurrence(shape.metadata), { oleFile, ...rasterOptions } = options
  if (!occurrence) return renderSheetShapeRaster(shape, { ...rasterOptions, maxWorkingBytes })
  const { width, height, matrix } = shape.geometry, dpr = options.dpr ?? 2
  const pixelWidth = Math.ceil(width * dpr), pixelHeight = Math.ceil(height * dpr), bytes = pixelWidth * pixelHeight * 4
  if (!Number.isFinite(dpr) || dpr < .25 || dpr > 4 || pixelWidth < 1 || pixelHeight < 1 || pixelWidth > 16384 || pixelHeight > 16384
    || !Number.isSafeInteger(bytes) || bytes > maxWorkingBytes) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '附件打印 Canvas 超过内存或尺寸预算。')
  const canvas = (options.createCanvas ?? (() => document.createElement('canvas')))()
  canvas.width = pixelWidth; canvas.height = pixelHeight
  try {
    const context = canvas.getContext('2d')
    if (!context) throw new SheetShapeError('SHEET_SHAPE_CANVAS', '无法绘制附件。')
    context.scale(pixelWidth / width, pixelHeight / height)
    paintOfficeOleCanvas(context, occurrence, width, height, oleFile)
    return { canvas, bytes, command: { kind: 'image', source: canvas, sourceVersion: options.sourceVersion, x: 0, y: 0, width, height,
      matrix: { ...matrix, e: matrix.e + (options.hostOffset?.x ?? GRID_HEADER_WIDTH), f: matrix.f + (options.hostOffset?.y ?? GRID_HEADER_HEIGHT) },
      drawingRef: { kind: 'shape', id: shape.id } }, dispose() { canvas.width = canvas.height = 1 } }
  } catch (error) { canvas.width = canvas.height = 1; throw error }
}
