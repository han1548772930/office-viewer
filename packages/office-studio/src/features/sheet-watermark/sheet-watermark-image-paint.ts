import type { SheetWatermarkImageConfig, SheetWatermarkImageRect } from '../../domain/sheet-watermark.ts'

const emptyRect: Readonly<SheetWatermarkImageRect> = { left: 0, top: 0, right: 0, bottom: 0 }
function limit(message: string): never { throw new RangeError(`SHEET_WATERMARK_RASTER_LIMIT: ${message}`) }
function dimensions(source: CanvasImageSource, config: SheetWatermarkImageConfig): [number, number] {
  const width = config.resource?.width ?? ('naturalWidth' in source ? source.naturalWidth : 'videoWidth' in source ? source.videoWidth : 'displayWidth' in source ? source.displayWidth : 'width' in source ? source.width : undefined)
  const height = config.resource?.height ?? ('naturalHeight' in source ? source.naturalHeight : 'videoHeight' in source ? source.videoHeight : 'displayHeight' in source ? source.displayHeight : 'height' in source ? source.height : undefined)
  if (typeof width !== 'number' || typeof height !== 'number' || !Number.isFinite(width * height) || width <= 0 || height <= 0) limit('图片裁剪或平铺缺少实际媒体尺寸。')
  return [width, height]
}
/** Clip the source explicitly so negative native crops become transparent
 * padding rather than invalid drawImage arguments or stretched edge pixels. */
function paintRegion(context: CanvasRenderingContext2D, source: CanvasImageSource, sourceWidth: number, sourceHeight: number,
  crop: SheetWatermarkImageRect, x: number, y: number, width: number, height: number): number {
  const sourceX = crop.left * sourceWidth, sourceY = crop.top * sourceHeight
  const selectedWidth = (1 - crop.left - crop.right) * sourceWidth, selectedHeight = (1 - crop.top - crop.bottom) * sourceHeight
  const left = Math.max(0, sourceX), top = Math.max(0, sourceY)
  const right = Math.min(sourceWidth, sourceX + selectedWidth), bottom = Math.min(sourceHeight, sourceY + selectedHeight)
  if (right <= left || bottom <= top) return 0
  context.drawImage(source, left, top, right - left, bottom - top,
    x + (left - sourceX) * width / selectedWidth, y + (top - sourceY) * height / selectedHeight,
    (right - left) * width / selectedWidth, (bottom - top) * height / selectedHeight)
  return 1
}
/** One image is painted inside its own box. Outer watermark/page repetition
 * remains with the caller, which provides the remaining total draw budget. */
export function paintSheetWatermarkImage(context: CanvasRenderingContext2D, source: CanvasImageSource, config: SheetWatermarkImageConfig,
  width: number, height: number, maxDraws: number): number {
  if (!config.crop && !config.fillRect && !config.tile) {
    if (maxDraws < 1) limit('图片水印绘制次数超过预算。')
    context.drawImage(source, 0, 0, width, height); return 1
  }
  const [sourceWidth, sourceHeight] = dimensions(source, config), crop = config.crop ?? emptyRect, tile = config.tile
  context.save()
  try {
    context.beginPath(); context.rect(0, 0, width, height); context.clip()
    if (!tile) {
      if (maxDraws < 1) limit('图片水印绘制次数超过预算。')
      const fill = config.fillRect ?? emptyRect
      paintRegion(context, source, sourceWidth, sourceHeight, crop, fill.left * width, fill.top * height,
        (1 - fill.left - fill.right) * width, (1 - fill.top - fill.bottom) * height)
      return 1
    }
    const tileWidth = sourceWidth * (1 - crop.left - crop.right) * tile.scaleX * 96 / (tile.dpi ?? 96)
    const tileHeight = sourceHeight * (1 - crop.top - crop.bottom) * tile.scaleY * 96 / (tile.dpi ?? 96)
    if (!Number.isFinite(tileWidth * tileHeight) || tileWidth <= 0 || tileHeight <= 0) limit('图片平铺尺寸无法表示。')
    const horizontal = ['tl', 'l', 'bl'].includes(tile.align) ? 0 : ['tr', 'r', 'br'].includes(tile.align) ? 1 : .5
    const vertical = ['tl', 't', 'tr'].includes(tile.align) ? 0 : ['bl', 'b', 'br'].includes(tile.align) ? 1 : .5
    const originX = (width - tileWidth) * horizontal + tile.offsetX, originY = (height - tileHeight) * vertical + tile.offsetY
    const firstX = Math.floor(-originX / tileWidth), lastX = Math.ceil((width - originX) / tileWidth) - 1
    const firstY = Math.floor(-originY / tileHeight), lastY = Math.ceil((height - originY) / tileHeight) - 1
    const count = (lastX - firstX + 1) * (lastY - firstY + 1)
    if (!Number.isSafeInteger(count) || count > maxDraws) limit('形状内图片平铺次数超过绘制预算。')
    for (let row = firstY; row <= lastY; row++) for (let column = firstX; column <= lastX; column++) {
      const flipX = (tile.flip === 'x' || tile.flip === 'xy') && column % 2 !== 0
      const flipY = (tile.flip === 'y' || tile.flip === 'xy') && row % 2 !== 0
      context.save()
      try {
        context.translate(originX + column * tileWidth + (flipX ? tileWidth : 0), originY + row * tileHeight + (flipY ? tileHeight : 0))
        if (flipX || flipY) context.scale(flipX ? -1 : 1, flipY ? -1 : 1)
        paintRegion(context, source, sourceWidth, sourceHeight, crop, 0, 0, tileWidth, tileHeight)
      } finally { context.restore() }
    }
    // Transparent/out-of-source tiles still consume loop work and admission.
    return count
  } finally { context.restore() }
}
