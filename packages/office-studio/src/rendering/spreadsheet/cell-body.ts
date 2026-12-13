import type { SheetCellImageHit } from './cell-image-hit.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import { SHEET_DEFAULT_TEXT_COLOR } from './interaction-theme.ts'
import type { SheetCellImage, SheetImageResource } from '../../domain/sheet-images.ts'
import type { DrawCommand, RenderRect } from '../contracts.ts'
import { isSheetCellImageVisible } from '../../features/sheet-images/sheet-cell-body-content.ts'
import { layoutSheetCellBody } from '../../features/sheet-workbench/sheet-cell-body-layout.ts'
import { sheetCellTextAlignment } from '../../features/sheet-workbench/sheet-cell-alignment.ts'
import { sheetCellShrinkToFit, sheetCellTextRotation, sheetCellWrapStrategy } from '../../features/sheet-workbench/sheet-cell-layout.ts'
import { rotatedSheetTextSize, sheetCellTextFont, sheetCellTextIndent, type SheetCellTextFontOverrides, type SheetTextMeasure } from '../../features/sheet-workbench/sheet-cell-text-layout.ts'
import { measureSpreadsheetText } from './text-metrics.ts'
import type { SheetCellTextHyperlinkHit } from './cell-text.ts'
import { sheetImageNormalizedCrop } from '../../features/sheet-images/sheet-image-placement.ts'

export interface SheetCellBodyPaintOptions {
  cell?: ExcelCellView; rect: RenderRect; clip: RenderRect; zoom: number; iconPadding?: number
  color?: string; underline?: boolean; strike?: boolean; fontOverrides?: SheetCellTextFontOverrides; measure?: SheetTextMeasure
  imageSource?: (resource: SheetImageResource, image: SheetCellImage) => CanvasImageSource | undefined
  imageLabel?: (resource: SheetImageResource) => string
  imagesVisible?: boolean
  imageHit?: (hit: SheetCellImageHit) => void
  hyperlinkHit?: (hit: SheetCellTextHyperlinkHit) => void
}

/** Canvas2D, WebGPU and print use the same ordered text/picture commands and merged/frozen cell clip. */
export function createSheetCellBodyCommands(options: SheetCellBodyPaintOptions): DrawCommand[] | undefined {
  const { cell, rect, clip, zoom } = options
  if (!cell) return undefined
  const direction = sheetCellTextRotation(cell), rotation = direction === 'v' ? 0 : direction, align = sheetCellTextAlignment(cell)
  const base = sheetCellTextFont(cell, zoom, options.fontOverrides), indent = align === 'center' ? 0 : sheetCellTextIndent(cell, base.originFontSize)
  const left = rect.x + 6 * zoom + (options.iconPadding ?? 0) + (align === 'left' ? indent : 0)
  const right = rect.x + rect.width - 6 * zoom - (align === 'right' ? indent : 0)
  const width = Math.max(0, right - left), height = Math.max(0, rect.height - 6 * zoom)
  const layoutFor = (scale: number) => layoutSheetCellBody(cell, { width, height, wrap: sheetCellWrapStrategy(cell) === 'wrap',
    stacked: direction === 'v', zoom: zoom * scale, fontOverrides: options.fontOverrides, measure: options.measure ?? measureSpreadsheetText })
  let layout = layoutFor(1)
  if (!layout) return undefined
  if (!width || !height || clip.width <= 0 || clip.height <= 0) return []
  let size = rotatedSheetTextSize(layout.width, layout.height, rotation)
  if (sheetCellShrinkToFit(cell)) {
    const scale = Math.max(0, Math.min(1, size.width ? width / size.width : 1,
      rotation || direction === 'v' || layout.lineCount > 1 ? size.height ? height / size.height : 1 : 1))
    if (!scale) return []
    if (scale < 1) { layout = layoutFor(scale)!; size = rotatedSheetTextSize(layout.width, layout.height, rotation) }
  }
  const radians = rotation * Math.PI / 180, cosine = Math.cos(radians), sine = Math.sin(radians)
  const minimumX = Math.min(0, layout.width * cosine, -layout.height * sine, layout.width * cosine - layout.height * sine)
  const minimumY = Math.min(0, layout.width * sine, layout.height * cosine, layout.width * sine + layout.height * cosine)
  const blockLeft = align === 'center' ? (left + right - size.width) / 2 : align === 'right' ? right - size.width : left
  const blockTop = cell.vertical === 'top' ? rect.y + 3 * zoom : cell.vertical === 'bottom' ? rect.y + rect.height - 3 * zoom - size.height : rect.y + (rect.height - size.height) / 2
  const matrix = { a: cosine, b: sine, c: -sine, d: cosine, e: blockLeft - minimumX, f: blockTop - minimumY }
  const position = (x: number, y: number) => ({ x: x * cosine - y * sine + matrix.e, y: x * sine + y * cosine + matrix.f })
  const commands: DrawCommand[] = []
  for (const piece of layout.fragments) {
    if (piece.kind === 'image') {
      if (options.imagesVisible === false || !isSheetCellImageVisible(piece.image)) continue
      const source = options.imageSource?.(piece.image.resource, piece.image)
      const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
      const drawing = record(piece.image.metadata?.publicDrawing), transform = record(drawing.transform), crop = record(drawing.srcRect)
      const imageRotation = typeof transform.angle === 'number' && Number.isFinite(transform.angle) ? transform.angle : 0
      const docSize = record(record(drawing.docTransform).size)
      const extent = (value: unknown, fallback: number) => typeof value === 'number' && Number.isFinite(value) && value > 0 ? value : fallback
      const originalSize = { width: extent(transform.width ?? docSize.width, piece.image.resource.width),
        height: extent(transform.height ?? docSize.height, piece.image.resource.height) }
      const cropValue = (field: string) => typeof crop[field] === 'number' && Number.isFinite(crop[field]) ? crop[field] as number : 0
      if (source) options.imageHit?.({ id: piece.image.id, resource: piece.image.resource, x: piece.left, y: piece.top,
        width: piece.width, height: piece.height, matrix, clip, rotation: imageRotation })
      if (source) commands.push({ kind: 'image', x: piece.left, y: piece.top, width: piece.width, height: piece.height, source, matrix, clip,
        rotation: imageRotation, flipX: transform.flipX === true, flipY: transform.flipY === true,
        opacity: typeof drawing.opacity === 'number' && Number.isFinite(drawing.opacity) ? Math.max(0, Math.min(1, drawing.opacity)) : 1,
        ...(Object.keys(crop).length ? { sourceRect: sheetImageNormalizedCrop({ left: cropValue('left'), right: cropValue('right'),
          top: cropValue('top'), bottom: cropValue('bottom') }, originalSize) } : {}) })
      else {
        const point = position(piece.left, piece.top + piece.height / 2)
        commands.push({ kind: 'text', ...point, text: options.imageLabel?.(piece.image.resource) ?? (piece.image.altText || '图片加载中'), font: base.font,
          color: options.color ?? cell.color ?? SHEET_DEFAULT_TEXT_COLOR, baseline: 'middle', rotation, clip })
      }
      continue
    }
    if (!piece.text) continue
    const color = options.color ?? (piece.hyperlink ? '#0563c1' : piece.color) ?? cell.color ?? SHEET_DEFAULT_TEXT_COLOR
    const point = position(piece.left, piece.top)
    commands.push({ kind: 'text', ...point, text: piece.text, font: piece.font, color, align: 'left', baseline: 'middle', rotation, clip })
    if (piece.hyperlink && options.hyperlinkHit) options.hyperlinkHit({ ...point, width: piece.width, height: piece.fontSize * 1.2, sine, cosine, clip,
      offset: piece.textOffset, tooltip: piece.hyperlinkTooltip })
    const decoration = (offset: number) => {
      const from = position(piece.left, piece.top + offset), to = position(piece.left + piece.width, piece.top + offset)
      commands.push({ kind: 'line', x1: from.x, y1: from.y, x2: to.x, y2: to.y, color, clip })
    }
    if (options.underline ?? (piece.hyperlink ? true : piece.underline) ?? cell.underline) decoration(piece.fontSize * .55)
    if (options.strike ?? piece.strike ?? cell.strike) decoration(0)
  }
  return commands
}
