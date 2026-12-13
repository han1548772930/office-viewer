import type { CellRange } from '../../domain/model.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { createCanvas2DDriver } from '../../rendering/canvas2d.ts'
import { createSpreadsheetScene } from '../../rendering/spreadsheet/scene.ts'
import { SpreadsheetGeometry, type SpreadsheetRenderSheet } from '../../rendering/spreadsheet/layout.ts'
import { sheetImageDrawCommands, sheetImagePaneLayouts } from '../sheet-images/sheet-image-layout.ts'
import { normalizeSheetPrintRange, SheetPrintError } from './sheet-print-model.ts'

export interface SheetScreenshotContext {
  presentationType?: 'image/png' | 'image/jpeg' | 'image/webp'
  sheet: SpreadsheetRenderSheet; range: CellRange; includeHeaders?: boolean; locale?: string
  imageSource(resource: SheetImageResource): CanvasImageSource | undefined
  overlayCommands?: readonly DrawCommand[]; drawingOrder?: Parameters<typeof createSpreadsheetScene>[2]['drawingOrder']
  canViewCell(row: number, column: number): boolean
  checkboxState?(row: number, column: number): { checked: boolean } | undefined
  sparklineContext?: Parameters<typeof createSpreadsheetScene>[2]['sparklineContext']
  conditionalFormatScopes?: Parameters<typeof createSpreadsheetScene>[2]['conditionalFormatScopes']
  conditionalFormatFormulas?: Parameters<typeof createSpreadsheetScene>[2]['conditionalFormatFormulas']
  watermark?: boolean; captureWatermark?(width: number, height: number): HTMLCanvasElement | undefined
}
/** Fixed FRange.getScreenshot is synchronous; this uses the shared Canvas2D
 * scene driver and already prepared resources, with the fixed 1.5x image scale. */
export function captureSheetScreenshot(context: SheetScreenshotContext): string {
  const range = normalizeSheetPrintRange(context.range), sheet = { ...context.sheet, freeze: { rows: 0, columns: 0 }, outline: undefined, backgroundImage: undefined,
    showGridlines: true, rowCount: Math.max(context.sheet.rowCount, range.endRow + 1), columnCount: Math.max(context.sheet.columnCount, range.endCol + 1) },
    geometry = new SpreadsheetGeometry(sheet), width = geometry.columns.offset(range.endCol + 1) - geometry.columns.offset(range.startCol),
    height = geometry.rows.offset(range.endRow + 1) - geometry.rows.offset(range.startRow), headers = context.includeHeaders === true,
    // The fixed screenshot contract reserves one output pixel for the trailing
    // grid border, avoiding a half-stroke crop at the last row/column.
    resultWidth = width + (headers ? geometry.headerWidth : 0) + 1 / 1.5, resultHeight = height + (headers ? geometry.headerHeight : 0) + 1 / 1.5,
    pixelWidth = Math.ceil(resultWidth * 1.5), pixelHeight = Math.ceil(resultHeight * 1.5)
  if (width <= 0 || height <= 0 || pixelWidth > 16384 || pixelHeight > 16384 || pixelWidth * pixelHeight * 4 > 128 * 1024 * 1024
    || (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1) > 250000) throw new SheetPrintError('SHEET_SCREENSHOT_LIMIT', '选区截图超过画布或单元格预算，请缩小选区。')
  const viewport = { width: width + geometry.headerWidth, height: height + geometry.headerHeight, zoom: 1,
    scrollLeft: geometry.columns.offset(range.startCol), scrollTop: geometry.rows.offset(range.startRow) },
    source = (resource: SheetImageResource) => { const image = context.imageSource(resource); if (!image) throw new SheetPrintError('SHEET_SCREENSHOT_MEDIA', '截图所需图片尚未加载，请等待或先查看目标区域。'); return image },
    scene = createSpreadsheetScene(geometry, viewport, { activeCell: '', selectedCells: [], suppressFillHandle: true, region: context.locale,
      canViewCell: context.canViewCell, imageSource: source, imageCommands: sheetImageDrawCommands(sheetImagePaneLayouts(geometry, viewport), source),
      overlayCommands: context.overlayCommands?.filter(command => !command.drawingOverlay), drawingOrder: context.drawingOrder, sparklineContext: context.sparklineContext,
      conditionalFormatScopes: context.conditionalFormatScopes, conditionalFormatFormulas: context.conditionalFormatFormulas, checkboxStaticState: context.checkboxState })
  const canvas = document.createElement('canvas'), driver = createCanvas2DDriver(canvas)
  let watermark: HTMLCanvasElement | undefined
  try {
    const dx = headers ? 0 : -geometry.headerWidth, dy = headers ? 0 : -geometry.headerHeight
    const commands: DrawCommand[] = scene.commands.map(command => {
      const matrix = command.matrix ?? { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
      return { ...command, matrix: { ...matrix, e: matrix.e + dx, f: matrix.f + dy },
        clip: command.clip ? { ...command.clip, x: command.clip.x + dx, y: command.clip.y + dy } : undefined }
    })
    if (context.watermark) {
      watermark = context.captureWatermark?.(resultWidth, resultHeight)
      if (!watermark) throw new SheetPrintError('SHEET_SCREENSHOT_WATERMARK', '截图水印尚未准备完成。')
      commands.push({ kind: 'image', x: 0, y: 0, width: resultWidth, height: resultHeight, source: watermark })
    }
    driver.resize(resultWidth, resultHeight, 1.5); driver.render({ width: resultWidth, height: resultHeight, background: '#ffffff', commands })
    const mimeType = context.presentationType === 'image/jpeg' || context.presentationType === 'image/webp' ? context.presentationType : 'image/png'
    const url = canvas.toDataURL(mimeType)
    if (!url.startsWith(`data:${mimeType};base64,`)) throw new SheetPrintError('SHEET_SCREENSHOT_ENCODING', '无法编码选区截图。')
    return url
  } finally { driver.dispose(); if (watermark) watermark.width = watermark.height = 1 }
}

export async function writeSheetScreenshotClipboard(source: string | Promise<string>, current: () => boolean): Promise<boolean> {
  // Start the clipboard write in the original user gesture; the promised Blob
  // may wait for the same Canvas/Worker preparation without losing activation.
  const image = Promise.resolve(source).then(value => {
    if (!current()) throw new SheetPrintError('SHEET_PRINT_STALE', '截图目标或权限已经改变。')
    const prefix = 'data:image/png;base64,'
    if (!value.startsWith(prefix)) throw new SheetPrintError('SHEET_SCREENSHOT_ENCODING', '截图PNG编码无效。')
    const binary = atob(value.slice(prefix.length)), bytes = new Uint8Array(binary.length)
    for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index)
    return new Blob([bytes], { type: 'image/png' })
  })
  try {
    if (!current() || !navigator.clipboard?.write || typeof ClipboardItem === 'undefined') throw new SheetPrintError('SHEET_SCREENSHOT_CLIPBOARD', '此浏览器不能写入PNG图片剪贴板。')
    await navigator.clipboard.write([new ClipboardItem({ 'image/png': image })])
    return current()
  } catch (reason) { void image.catch(() => undefined); throw reason }
}
