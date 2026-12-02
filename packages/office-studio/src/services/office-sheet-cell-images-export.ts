import type { SpreadsheetCell, WorkbookModel } from '../domain/model.ts'
import type { SheetImageResource } from '../domain/sheet-images.ts'
import type { DrawingAffineGeometry } from '../domain/drawing-affine.ts'
import { drawingAffineBounds } from '../domain/drawing-affine.ts'
import { cloneModel } from '../domain/serialization.ts'
import { sheetModelCellViewAt } from './excelViewAdapter.ts'
import { sheetClipboardObjectAxes } from '../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { authoredSheetCellImages } from '../features/sheet-images/sheet-cell-body-content.ts'
import { sheetCellImageToPublicBody } from '../features/sheet-images/sheet-image-public.ts'
import { createSheetCellBodyCommands } from '../rendering/spreadsheet/cell-body.ts'
import { formulaCellImageRect } from '../features/formula/formula-image-layout.ts'
import { readFormulaPresentation } from '../features/formula/formula-presentation.ts'
import { intersectRect } from '../rendering/geometry.ts'
import { imageCommandGeometry } from '../rendering/image-geometry.ts'
import { decodeSheetImageSource, readSheetImageResources } from '../features/sheet-images/sheet-image-io.ts'
import { sheetImageResourceFromDataUrl } from '../features/sheet-images/sheet-image-source.ts'
import { yieldFormulaHost } from '../compute/formula-workbook-codec.ts'

export interface SheetCellImageExportPreparationOptions {
  signal?: AbortSignal; deadline?: number; isCurrent?: () => boolean; maxWorkingBytes?: number
}
export interface OfficeSheetCellImageProjection {
  version: 1
  pictures: Array<{ drawingId: string; geometry: DrawingAffineGeometry; resource?: SheetImageResource;
    crop?: { left: number; right: number; top: number; bottom: number }; opacity?: number; visible: boolean }>
}
export function hasSheetCellImageExport(workbook: WorkbookModel): boolean {
  return workbook.sheets.some(sheet => Object.values(sheet.cells).some(cell => !cell.formula && (cell.image || cell.metadata?.publicBody)))
}
interface CellImageExportSource { drawingId: string; resource: SheetImageResource }
const cropFromSource = (source: { x: number; y: number; width: number; height: number }, width: number, height: number) => ({
  left: width * source.x / source.width, right: width * (1 - source.x - source.width) / source.width,
  top: height * source.y / source.height, bottom: height * (1 - source.y - source.height) / source.height })

/** Browser font measurements and image clipping precede the native writer; author cells remain detached and complete. */
export async function prepareSheetCellImageExport(workbook: WorkbookModel, options: SheetCellImageExportPreparationOptions = {}): Promise<WorkbookModel> {
  const check = () => {
    if (options.signal?.aborted || options.isCurrent?.() === false) throw new DOMException('单元格图片导出已取消。', 'AbortError')
    if (options.deadline !== undefined && performance.now() >= options.deadline) throw new Error('单元格图片导出准备超时。')
  }
  const result: WorkbookModel = { ...workbook, sheets: [...workbook.sheets] }, budget = options.maxWorkingBytes ?? 256 * 1024 * 1024
  let processed = 0
  check()
  for (const [sheetIndex, sheet] of workbook.sheets.entries()) {
    const owners = Object.values(sheet.cells).filter(cell => !cell.formula && authoredSheetCellImages(cell).length)
    if (!owners.length) continue
    const axes = sheetClipboardObjectAxes(workbook, sheet), cells = { ...sheet.cells }
    for (const source of owners) {
      check()
      const merge = sheet.mergedRanges.find(range => source.row >= range.startRow && source.row <= range.endRow && source.col >= range.startCol && source.col <= range.endCol)
      const mergedFollower = !!merge && (merge.startRow !== source.row || merge.startCol !== source.col)
      const rowEnd = !mergedFollower && merge ? merge.endRow : source.row, colEnd = !mergedFollower && merge ? merge.endCol : source.col
      const rect = { x: axes.columns.offset(source.col), y: axes.rows.offset(source.row),
        width: axes.columns.offset(colEnd + 1) - axes.columns.offset(source.col), height: axes.rows.offset(rowEnd + 1) - axes.rows.offset(source.row) }
      const images = authoredSheetCellImages(source), byDrawing = new Map(images.map(image => [image.id, image]))
      const view = sheetModelCellViewAt(workbook, sheet, source.row, source.col)
      const commands = mergedFollower ? undefined : createSheetCellBodyCommands({ cell: view, rect, clip: rect, zoom: 1,
        imageSource: (resource, image) => ({ drawingId: image.id, resource } satisfies CellImageExportSource) as unknown as CanvasImageSource })
      const pictures: OfficeSheetCellImageProjection['pictures'] = []
      if (commands) for (const command of commands) {
        if (command.kind !== 'image') continue
        const token = command.source as unknown as CellImageExportSource, image = byDrawing.get(token.drawingId)
        if (!image || image.resource.source !== token.resource.source) throw new TypeError('单元格正文图片投影来源不匹配。')
        const rendered = imageCommandGeometry(command)
        if (!rendered) continue
        const geometry = { width: rendered.rect.width, height: rendered.rect.height, matrix: {
          a: (rendered.points[2]! - rendered.points[0]!) / rendered.rect.width,
          b: (rendered.points[3]! - rendered.points[1]!) / rendered.rect.width,
          c: (rendered.points[6]! - rendered.points[0]!) / rendered.rect.height,
          d: (rendered.points[7]! - rendered.points[1]!) / rendered.rect.height, e: rendered.points[0]!, f: rendered.points[1]! } }
        const transform = geometry.matrix, opacity = command.opacity ?? 1
        const bounds = drawingAffineBounds(geometry), clipped = intersectRect({ x: bounds.left, y: bounds.top, width: bounds.width, height: bounds.height }, rect)
        const visible = clipped.width > 0 && clipped.height > 0
        if (!visible) { pictures.push({ drawingId: image.id, geometry, visible: false }); continue }
        const partial = clipped.x > bounds.left + 1e-7 || clipped.y > bounds.top + 1e-7
          || clipped.width < bounds.width - 1e-7 || clipped.height < bounds.height - 1e-7
        const unrotated = Math.abs(transform.a - 1) < 1e-7 && Math.abs(transform.d - 1) < 1e-7 && Math.abs(transform.b) < 1e-7 && Math.abs(transform.c) < 1e-7
        if (!partial) pictures.push({ drawingId: image.id, geometry, visible, opacity,
          ...(command.sourceRect ? { crop: cropFromSource(rendered.sourceRect, geometry.width, geometry.height) } : {}) })
        else if (unrotated) pictures.push({ drawingId: image.id,
          geometry: { width: clipped.width, height: clipped.height, matrix: { a: 1, b: 0, c: 0, d: 1, e: clipped.x, f: clipped.y } }, visible, opacity,
          crop: cropFromSource({ x: rendered.sourceRect.x + (clipped.x - bounds.left) / bounds.width * rendered.sourceRect.width,
            y: rendered.sourceRect.y + (clipped.y - bounds.top) / bounds.height * rendered.sourceRect.height,
            width: clipped.width / bounds.width * rendered.sourceRect.width, height: clipped.height / bounds.height * rendered.sourceRect.height }, clipped.width, clipped.height) })
        else {
          const width = Math.max(1, Math.ceil(clipped.width)), height = Math.max(1, Math.ceil(clipped.height))
          if (typeof document === 'undefined' || width * height * 4 + image.resource.width * image.resource.height * 4 + image.resource.source.length * 2 > budget) {
            throw new RangeError('旋转单元格图片裁切超过可用导出内存或缺少 Canvas 宿主。')
          }
          const [actual] = await readSheetImageResources([image.resource], { signal: options.signal, current: () => { check(); return true } })
          check()
          const decoded = await decodeSheetImageSource(actual!.source, options.signal), canvas = document.createElement('canvas')
          try {
            check(); canvas.width = width; canvas.height = height
            const context = canvas.getContext('2d')
            if (!context) throw new Error('无法准备单元格图片的原生裁切投影。')
            context.setTransform(geometry.matrix.a, geometry.matrix.b, geometry.matrix.c, geometry.matrix.d,
              geometry.matrix.e - clipped.x, geometry.matrix.f - clipped.y)
            context.globalAlpha = opacity
            context.drawImage(decoded, rendered.sourceRect.x * decoded.naturalWidth, rendered.sourceRect.y * decoded.naturalHeight,
              rendered.sourceRect.width * decoded.naturalWidth, rendered.sourceRect.height * decoded.naturalHeight, 0, 0, geometry.width, geometry.height)
            const resource = sheetImageResourceFromDataUrl(canvas.toDataURL('image/png'), image.resource.name, `cell-projection-${image.id}`)
            pictures.push({ drawingId: image.id, resource, visible,
              geometry: { width: clipped.width, height: clipped.height, matrix: { a: 1, b: 0, c: 0, d: 1, e: clipped.x, f: clipped.y } } })
          } finally { decoded.src = ''; canvas.width = canvas.height = 1 }
        }
      }
      else if (!mergedFollower) for (const image of images) {
        const presentation = readFormulaPresentation(image)
        const fitted = formulaCellImageRect(rect, image.resource, presentation?.kind === 'image' ? presentation : undefined, 1)
        pictures.push({ drawingId: image.id, visible: rect.width > 0 && rect.height > 0,
          geometry: { width: Math.max(1e-6, fitted.width), height: Math.max(1e-6, fitted.height), matrix: { a: 1, b: 0, c: 0, d: 1, e: fitted.x, f: fitted.y } } })
      }
      // Hidden/fully clipped owners still retain each native picture and its proof, without exposing it on the sheet.
      for (const image of images) if (!pictures.some(picture => picture.drawingId === image.id)) pictures.push({ drawingId: image.id, visible: false,
        geometry: { width: image.resource.width, height: image.resource.height, matrix: { a: 1, b: 0, c: 0, d: 1, e: rect.x, f: rect.y } } })
      const cell: SpreadsheetCell = cloneModel(source)
      cell.metadata = { ...cell.metadata, publicBody: sheetCellImageToPublicBody(source),
        officeSheetCellImageProjection: { version: 1, pictures } satisfies OfficeSheetCellImageProjection }
      cells[source.id] = cell
      if (++processed % 64 === 0) { await yieldFormulaHost(); check() }
    }
    result.sheets[sheetIndex] = { ...sheet, cells }
  }
  check(); return result
}
