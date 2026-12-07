import type { SheetWatermarkModel, SheetWatermarkTextConfig, SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import { normalizeSheetWatermark, normalizeSheetWatermarkUser } from './sheet-watermark-model.ts'
import { prepareSheetWatermarkImage, type SheetWatermarkPreparationOptions } from './sheet-watermark-io.ts'
import { decodeSheetImageSource } from '../sheet-images/sheet-image-io.ts'
import { paintSheetWatermarkImage } from './sheet-watermark-image-paint.ts'
import { assertSheetWatermarkRichTextLayout, layoutSheetWatermarkRichTextCooperatively, sheetWatermarkRichTextBounds, type SheetWatermarkRichTextLayout } from './sheet-watermark-rich-text-layout.ts'
import { DocumentTextPreparation, type DocumentTextWorkerFactories } from '../document/layout/document-text-preparation.ts'
import { createTextMeasurer } from '../document/layout/document-text-layout.ts'
import { renderSheetShapeRasterSteps, type SheetShapeRaster, type SheetShapeRasterOptions } from '../sheet-shapes/sheet-shape-renderer.ts'
import { paintSheetWatermarkRichTextSteps } from './sheet-watermark-rich-text-paint'
import { runRasterSteps, runRasterStepsAsync, type DrawingMLRasterStep } from '../sheet-shapes/drawingml-effect-raster'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { sheetWatermarkPaintFills, sheetWatermarkPaintResources } from './sheet-watermark-paint-resources.ts'

export const SHEET_WATERMARK_RASTER_MAX_PIXELS = 16_777_216
export const SHEET_WATERMARK_RASTER_MAX_DRAWS = 4096
export const SHEET_WATERMARK_OFFICE_MAX_PNG_BYTES = 8 * 1024 * 1024
export interface SheetWatermarkRasterOptions {
  computeClientFactory?: DocumentTextWorkerFactories['computeClientFactory']
  image?: CanvasImageSource; user?: SheetWatermarkUser; pixelRatio?: number; maxPixels?: number; maxDraws?: number
  createCanvas?: () => HTMLCanvasElement
  richTextLayout?: SheetWatermarkRichTextLayout
  imageSource?(resource: SheetImageResource): CanvasImageSource | undefined
  maxWorkingBytes?: number
  signal?: AbortSignal
}
export interface SheetWatermarkRasterTile {
  canvas: HTMLCanvasElement; width: number; height: number; offsetX: number; offsetY: number; repeat: boolean
}
export interface SheetWatermarkOfficeTile {
  source: string; width: number; height: number; offsetX: number; offsetY: number; repeat: boolean
}
export function sheetWatermarkFont(config: Pick<SheetWatermarkTextConfig, 'fontSize' | 'bold' | 'italic' | 'fontFamily'>): string {
  return `${config.italic ? 'italic ' : ''}${config.bold ? 'bold ' : ''}${config.fontSize}px ${config.fontFamily ? JSON.stringify(config.fontFamily) : 'Arial'}`
}
export function sheetWatermarkText(model: SheetWatermarkModel, user: SheetWatermarkUser = {}): string {
  if (model.type === 'text') return model.config.text?.content ?? ''
  if (model.type !== 'userInfo') return ''
  const config = model.config.userInfo!
  user = normalizeSheetWatermarkUser(user)
  const content = (['name', 'email', 'phone', 'uid'] as const).flatMap(key => config[key] && user[key] ? [user[key]!] : []).join(' ')
  if (content.length + (content ? 1 : 0) > 32_768) limit('用户信息水印文字超过32768字符。')
  return content ? `${content} ` : ''
}
function limit(message: string): never { throw new RangeError(`SHEET_WATERMARK_RASTER_LIMIT: ${message}`) }
function budget(value: number | undefined, maximum: number): number {
  if (value === undefined) return maximum
  if (!Number.isSafeInteger(value) || value < 1) limit('水印绘制预算必须是正整数。')
  return Math.min(value, maximum)
}
function canvasFor(width: number, height: number, ratio: number, options: SheetWatermarkRasterOptions): HTMLCanvasElement {
  const pixelsX = Math.max(1, Math.ceil(width * ratio)), pixelsY = Math.max(1, Math.ceil(height * ratio))
  if (!Number.isFinite(pixelsX * pixelsY) || pixelsX * pixelsY > budget(options.maxPixels, SHEET_WATERMARK_RASTER_MAX_PIXELS)) limit('水印位图超过像素预算。')
  const canvas = (options.createCanvas ?? (() => document.createElement('canvas')))()
  canvas.width = pixelsX; canvas.height = pixelsY
  return canvas
}
function contextFor(canvas: HTMLCanvasElement): CanvasRenderingContext2D {
  const context = canvas.getContext('2d')
  if (!context) throw new Error('SHEET_WATERMARK_CANVAS: 无法创建水印绘制上下文。')
  return context
}
function rotateBounds(bounds: { left: number; top: number; right: number; bottom: number }, degrees: number) {
  const radians = degrees % 360 * Math.PI / 180, cos = Math.cos(radians), sin = Math.sin(radians)
  const points = [[bounds.left, bounds.top], [bounds.right, bounds.top], [bounds.right, bounds.bottom], [bounds.left, bounds.bottom]]
    .map(([x, y]) => ({ x: x! * cos - y! * sin, y: x! * sin + y! * cos }))
  return { left: Math.floor(Math.min(...points.map(point => point.x)) - 1), top: Math.floor(Math.min(...points.map(point => point.y)) - 1),
    right: Math.ceil(Math.max(...points.map(point => point.x)) + 1), bottom: Math.ceil(Math.max(...points.map(point => point.y)) + 1) }
}
/** One transparent tile owns rotation, alpha and overflow wrapping. Logical
 * periods stay fractional; both UI patterns and DrawingML use these extents,
 * independently of the integer PNG backing-store resolution. */
export function createSheetWatermarkRasterTile(raw: SheetWatermarkModel, options: SheetWatermarkRasterOptions = {}): SheetWatermarkRasterTile | undefined {
  return runRasterSteps(sheetWatermarkRasterSteps(raw, options))
}
export function createSheetWatermarkRasterTileAsync(raw: SheetWatermarkModel, options: SheetWatermarkRasterOptions = {}): Promise<SheetWatermarkRasterTile | undefined> {
  return runRasterStepsAsync(sheetWatermarkRasterSteps(raw, options))
}
function* sheetWatermarkRasterSteps(raw: SheetWatermarkModel, options: SheetWatermarkRasterOptions): Generator<DrawingMLRasterStep, SheetWatermarkRasterTile | undefined, void> {
  const model = normalizeSheetWatermark(raw), config = model.config[model.type]!, ratio = options.pixelRatio ?? 2
  if (model.type === 'text' && model.config.text?.richText && options.richTextLayout) assertSheetWatermarkRichTextLayout(model.config.text.richText, options.richTextLayout)
  if (!Number.isFinite(ratio) || ratio <= 0 || ratio > 4) limit('水印像素比例无效。')
  const workingBytes = options.maxWorkingBytes ?? 64 * 1024 * 1024
  if (!Number.isSafeInteger(workingBytes) || workingBytes < 1) limit('水印工作内存预算必须是正整数。')
  const text = sheetWatermarkText(model, options.user), image = model.type === 'image' ? options.image : undefined
  if (model.type === 'image' ? !image : !text) return undefined
  const measureCanvas = canvasFor(1, 1, 1, options), measure = contextFor(measureCanvas)
  let contentWidth: number, contentHeight: number, bounds: { left: number; top: number; right: number; bottom: number }
  let scaleX = 1, scaleY = 1, textX = 0, textY = 0
  const style = model.type === 'image' ? undefined : model.type === 'text' ? model.config.text! : model.config.userInfo!
  if (style) {
    if (model.type === 'text' && model.config.text?.richText) {
      const rich = model.config.text.richText
      if (!options.richTextLayout) { measureCanvas.width = measureCanvas.height = 1; throw new Error('SHEET_WATERMARK_TEXT_NOT_PREPARED: 分段水印尚未完成共享文字布局。') }
      contentWidth = options.richTextLayout.width; contentHeight = options.richTextLayout.height
      bounds = sheetWatermarkRichTextBounds(rich, options.richTextLayout, config.rotate)
    } else {
    measure.font = sheetWatermarkFont(style); measure.direction = style.direction; measure.textAlign = 'start'; measure.textBaseline = 'alphabetic'
    const metrics = measure.measureText(text), rtl = style.direction === 'rtl'
    contentWidth = metrics.width; contentHeight = style.fontSize
    bounds = { left: Number.isFinite(metrics.actualBoundingBoxLeft) ? -metrics.actualBoundingBoxLeft : rtl ? -metrics.width : 0,
      right: Number.isFinite(metrics.actualBoundingBoxRight) ? metrics.actualBoundingBoxRight : rtl ? 0 : metrics.width,
      top: Number.isFinite(metrics.actualBoundingBoxAscent) ? -metrics.actualBoundingBoxAscent : -style.fontSize,
      bottom: Number.isFinite(metrics.actualBoundingBoxDescent) ? metrics.actualBoundingBoxDescent : style.fontSize / 4 }
    if (style.fitWidth !== undefined && style.fitHeight !== undefined) {
      const natural = { ...bounds }
      if (!(natural.right > natural.left)) { natural.left = rtl ? -Math.max(1, metrics.width) : 0; natural.right = natural.left + Math.max(1, metrics.width) }
      if (!(natural.bottom > natural.top)) { natural.top = -style.fontSize; natural.bottom = 0 }
      contentWidth = style.fitWidth; contentHeight = style.fitHeight
      scaleX = contentWidth / (natural.right - natural.left); scaleY = contentHeight / (natural.bottom - natural.top)
      // Native VML text paths rotate about the fitted shape's centre.
      bounds = { left: -contentWidth / 2, top: -contentHeight / 2, right: contentWidth / 2, bottom: contentHeight / 2 }
      textX = bounds.left - natural.left * scaleX; textY = bounds.top - natural.top * scaleY
    }
    }
  } else {
    const config = model.config.image!
    contentWidth = config.width; contentHeight = config.maintainAspectRatio ? config.width / config.originRatio : config.height
    bounds = { left: 0, top: 0, right: contentWidth, bottom: contentHeight }
  }
  measureCanvas.width = measureCanvas.height = 1
  if (![contentWidth, contentHeight, ...Object.values(bounds)].every(Number.isFinite)) limit('水印文字或图片边界无法表示。')
  const rich = model.type === 'text' ? model.config.text?.richText : undefined
  const frame = { left: rich ? -rich.width / 2 : bounds.left, top: rich ? -rich.height / 2 : bounds.top, width: contentWidth, height: contentHeight }
  let contentRaster: SheetShapeRaster | undefined, painted = 0
  function* drawContent(context: CanvasRenderingContext2D, workingBytes: number, prepared: SheetShapeRasterOptions = { computeClientFactory: options.computeClientFactory }): Generator<DrawingMLRasterStep, void, void> {
    if (rich) {
      painted += yield* paintSheetWatermarkRichTextSteps(context, rich, options.richTextLayout!,
        budget(options.maxDraws, SHEET_WATERMARK_RASTER_MAX_DRAWS) - painted, { ...prepared, imageSource: options.imageSource, createCanvas: options.createCanvas,
          effectRotation: config.rotate, dpr: ratio, maxWorkingBytes: workingBytes, signal: options.signal })
    } else if (style) {
      context.font = sheetWatermarkFont(style); context.direction = style.direction; context.textAlign = 'start'; context.textBaseline = 'alphabetic'
      if (textX || textY) context.translate(textX, textY)
      if (scaleX !== 1 || scaleY !== 1) context.scale(scaleX, scaleY)
      context.fillStyle = style.color; context.fillText(text, 0, 0); painted++
    } else painted += paintSheetWatermarkImage(context, image!, model.config.image!, contentWidth, contentHeight,
      budget(options.maxDraws, SHEET_WATERMARK_RASTER_MAX_DRAWS) - painted)
  }
  try {
  if (config.shape || rich?.paragraphs.some(paragraph => paragraph.runs.some(run => run.paint))) {
    contentRaster = yield* renderSheetShapeRasterSteps({ id: 'watermark-content', source: config.shape?.source ?? { kind: 'preset', preset: 'rect' },
      geometry: { width: contentWidth, height: contentHeight, matrix: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 } },
      shapeData: { version: 1, fill: config.shape?.fill ?? { kind: 'none' }, stroke: config.shape?.stroke ?? { width: 0, fill: { kind: 'none' } },
        ...(config.shape?.effects ? { effects: config.shape.effects } : {}) } },
    { computeClientFactory: options.computeClientFactory, dpr: Math.max(.25, ratio), maxWorkingBytes: workingBytes, createCanvas: options.createCanvas, imageSource: options.imageSource, signal: options.signal,
      paintFills: sheetWatermarkPaintFills(model),
      hostOffset: { x: 0, y: 0 }, effectRotation: config.rotate, clipContentToShape: model.type === 'image',
      contentBounds: { left: bounds.left - frame.left, top: bounds.top - frame.top, right: bounds.right - frame.left, bottom: bounds.bottom - frame.top },
      paintContentSteps: function* (target, _rect, prepared) {
        target.translate(-frame.left, -frame.top)
        yield* drawContent(target, workingBytes - target.canvas.width * target.canvas.height * 4, prepared)
      } })
    const command = contentRaster.command
    if (command.kind !== 'image') throw new Error('SHEET_WATERMARK_CANVAS: 水印内容未生成图像。')
    bounds = { left: frame.left + command.x, top: frame.top + command.y, right: frame.left + command.x + command.width, bottom: frame.top + command.y + command.height }
  }
  const rotated = rotateBounds(bounds, config.rotate)
  const width = config.repeat ? contentWidth + config.spacingX : rotated.right - rotated.left
  const height = config.repeat ? contentHeight + config.spacingY : rotated.bottom - rotated.top
  if (width <= 0 || height <= 0) limit('水印重复间距须保持正向推进。')
  const canvas = canvasFor(width, height, ratio, options)
  if (canvas.width * canvas.height * 4 + (contentRaster?.bytes ?? 0) > workingBytes) { canvas.width = canvas.height = 1; limit('水印内容与平铺位图超过聚合工作内存预算。') }
  try {
  const context = contextFor(canvas)
  context.setTransform(canvas.width / width, 0, 0, canvas.height / height, 0, 0)
  context.globalAlpha = config.opacity
  function* draw(x: number, y: number): Generator<DrawingMLRasterStep, void, void> {
    context.save()
    try {
    context.translate(x, y); context.rotate(config.rotate % 360 * Math.PI / 180)
    if (config.flipX || config.flipY) {
      const centreX = frame.left + frame.width / 2, centreY = frame.top + frame.height / 2
      context.translate(centreX, centreY); context.scale(config.flipX ? -1 : 1, config.flipY ? -1 : 1); context.translate(-centreX, -centreY)
    }
    if (contentRaster) { context.drawImage(contentRaster.canvas, bounds.left, bounds.top, bounds.right - bounds.left, bounds.bottom - bounds.top); painted++ }
    else yield* drawContent(context, workingBytes - canvas.width * canvas.height * 4)
    if (painted > budget(options.maxDraws, SHEET_WATERMARK_RASTER_MAX_DRAWS)) limit('水印绘制超过累计预算。')
    } finally { context.restore() }
  }
  if (config.repeat) {
    const firstX = Math.ceil(-rotated.right / width), lastX = Math.floor((width - rotated.left) / width)
    const firstY = Math.ceil(-rotated.bottom / height), lastY = Math.floor((height - rotated.top) / height)
    const draws = (lastX - firstX + 1) * (lastY - firstY + 1)
    if (!Number.isSafeInteger(draws) || draws > budget(options.maxDraws, SHEET_WATERMARK_RASTER_MAX_DRAWS)) {
      canvas.width = canvas.height = 1; limit('旋转后的水印重叠次数超过绘制预算。')
    }
    for (let y = firstY; y <= lastY; y++) for (let x = firstX; x <= lastX; x++) yield* draw(x * width, y * height)
  } else yield* draw(-rotated.left, -rotated.top)
  return { canvas, width, height, offsetX: config.x + (config.repeat ? 0 : rotated.left), offsetY: config.y + (config.repeat ? 0 : rotated.top), repeat: config.repeat }
  } catch (reason: unknown) { canvas.width = canvas.height = 1; throw reason }
  } finally { contentRaster?.dispose() }
}

export function paintSheetWatermarkViewport(canvas: HTMLCanvasElement, tile: SheetWatermarkRasterTile, width: number, height: number, pixelRatio = 1): void {
  if (!Number.isFinite(pixelRatio) || pixelRatio < 1 || pixelRatio > 4) limit('水印可视区域像素比例无效。')
  const pixelsX = Math.ceil(width * pixelRatio), pixelsY = Math.ceil(height * pixelRatio)
  if (!Number.isFinite(pixelsX * pixelsY) || width <= 0 || height <= 0 || pixelsX * pixelsY > SHEET_WATERMARK_RASTER_MAX_PIXELS) limit('水印可视区域超过像素预算。')
  canvas.width = Math.max(1, pixelsX); canvas.height = Math.max(1, pixelsY)
  const context = contextFor(canvas)
  context.setTransform(canvas.width / width, 0, 0, canvas.height / height, 0, 0)
  if (tile.repeat) {
    const pattern = context.createPattern(tile.canvas, 'repeat')
    if (!pattern) throw new Error('SHEET_WATERMARK_CANVAS: 无法创建水印平铺图案。')
    pattern.setTransform({ a: tile.width / tile.canvas.width, d: tile.height / tile.canvas.height, e: tile.offsetX, f: tile.offsetY })
    context.fillStyle = pattern; context.fillRect(0, 0, width, height)
  } else context.drawImage(tile.canvas, tile.offsetX, tile.offsetY, tile.width, tile.height)
}

export interface SheetWatermarkOfficeOptions extends SheetWatermarkPreparationOptions, DocumentTextWorkerFactories { userName?: string; user?: SheetWatermarkUser; maxWorkingBytes?: number }
function userFor(options: SheetWatermarkOfficeOptions): SheetWatermarkUser {
  const name = options.userName ?? 'local-user'
  return normalizeSheetWatermarkUser({ name, uid: name, ...normalizeSheetWatermarkUser(options.user ?? {}) })
}
async function waitForFonts(watermark: SheetWatermarkModel, user: SheetWatermarkUser, signal?: AbortSignal): Promise<void> {
  if (signal?.aborted) throw new DOMException('水印字体准备已取消。', 'AbortError')
  if (typeof document === 'undefined' || !document.fonts) return
  await new Promise<void>((resolve, reject) => {
    const cleanup = () => signal?.removeEventListener('abort', abort)
    const abort = () => { cleanup(); reject(new DOMException('水印字体准备已取消。', 'AbortError')) }
    signal?.addEventListener('abort', abort, { once: true })
    const config = watermark.type === 'text' ? watermark.config.text : watermark.type === 'userInfo' ? watermark.config.userInfo : undefined
    const text = config ? sheetWatermarkText(watermark, user) : ''
    let ready: Promise<unknown>
    try {
      const rich = watermark.type === 'text' ? watermark.config.text?.richText : undefined
      if (rich) {
        const samples = new Map<string, Set<string>>()
        for (const paragraph of rich.paragraphs) for (const run of paragraph.runs) if (run.text) {
          const font = sheetWatermarkFont(run), values = samples.get(font) ?? new Set<string>(); values.add(run.text); samples.set(font, values)
        }
        ready = Promise.all([document.fonts.ready, ...[...samples].map(([font, values]) => document.fonts.load(font, [...values].join('')))])
      } else ready = config && text ? Promise.all([document.fonts.ready, document.fonts.load(sheetWatermarkFont(config), text)]) : document.fonts.ready
    }
    catch (reason) { cleanup(); reject(reason); return }
    void ready.then(() => { cleanup(); resolve() }, (reason: unknown) => { cleanup(); reject(reason) })
    if (signal?.aborted) abort()
  })
}
function rasterWorkingBudget(watermark: SheetWatermarkModel, user: SheetWatermarkUser, maxWorkingBytes = 256 * 1024 * 1024): { maxPixels: number; textCacheBytes: number; canvasWorkingBytes: number } {
  if (!Number.isSafeInteger(maxWorkingBytes) || maxWorkingBytes < 1) limit('水印工作内存预算必须是正整数。')
  const author = JSON.stringify(watermark), profile = JSON.stringify(user)
  const controls = (author.length + profile.length) * 2 + new TextEncoder().encode(author).byteLength + new TextEncoder().encode(profile).byteLength
  const resources = new Map(sheetWatermarkPaintResources(watermark).map(resource => [resource.source, resource]))
  const resource = watermark.type === 'image' ? watermark.config.image?.resource : undefined
  if (resource) resources.set(resource.source, resource)
  const decoded = [...resources.values()].reduce((bytes, resource) => bytes + resource.width * resource.height * 4, 0)
  const rich = watermark.type === 'text' ? watermark.config.text?.richText : undefined
  const glyphs = rich?.paragraphs.reduce((count, paragraph) => count + paragraph.runs.reduce((count, run) => count + run.text.length, 0), 0) ?? 0
  const runs = rich?.paragraphs.reduce((count, paragraph) => count + paragraph.runs.length, 0) ?? 0
  const tabs = rich?.paragraphs.reduce((count, paragraph) => count + (paragraph.tabStops?.length ?? 0), 0) ?? 0
  // Conservative control/layout/measurement envelope. Cache and PNG capacity
  // share the caller's one task budget; this is not a heap measurement.
  const layoutBytes = glyphs * 768 + runs * 256 + tabs * 128 + (rich?.paragraphs.length ?? 0) * 256
  const remaining = maxWorkingBytes - controls - decoded - layoutBytes - 65_536
  const textCacheBytes = rich ? Math.min(16 * 1024 * 1024, Math.floor(remaining / 4)) : 0
  if (remaining < 20 || rich && textCacheBytes < 4096) limit('作者配置、字体布局与图片解码超过水印工作内存预算。')
  // Conservative allocation envelope: 4 bytes Canvas backing + up to 4 bytes
  // PNG encoder/output + base64 UTF-16 (about 11 bytes), rounded up to 20.
  // This preflight is a resource limit, not a measurement of browser internals.
  const hasPaint = watermark.config[watermark.type]?.shape || rich?.paragraphs.some(paragraph => paragraph.runs.some(run => run.paint))
  const pixels = Math.min(SHEET_WATERMARK_RASTER_MAX_PIXELS, Math.floor((remaining - textCacheBytes) / (hasPaint ? 48 : 20)))
  if (pixels < 1) limit('作者配置、用户上下文与图片解码超过水印工作内存预算。')
  return { maxPixels: pixels, textCacheBytes, canvasWorkingBytes: remaining - textCacheBytes - pixels * 16 }
}
async function prepareRaster(raw: SheetWatermarkModel, options: SheetWatermarkOfficeOptions): Promise<{ watermark: SheetWatermarkModel; tile: SheetWatermarkRasterTile }> {
  const current = () => { if (options.signal?.aborted || options.current && !options.current()) throw new DOMException('水印绘制已取消。', 'AbortError') }
  current()
  const watermark = await prepareSheetWatermarkImage(raw, options), config = watermark.config[watermark.type]!, user = userFor(options)
  const { maxPixels, textCacheBytes, canvasWorkingBytes } = rasterWorkingBudget(watermark, user, options.maxWorkingBytes)
  let image: HTMLImageElement | undefined, tile: SheetWatermarkRasterTile | undefined, transferred = false
  const paintImages = new Map<string, HTMLImageElement>()
  try {
    for (const resource of sheetWatermarkPaintResources(watermark)) {
      current()
      if (!paintImages.has(resource.source)) paintImages.set(resource.source, await decodeSheetImageSource(resource.source, options.signal))
      const decoded = paintImages.get(resource.source)!
      if (decoded.naturalWidth !== resource.width || decoded.naturalHeight !== resource.height) throw new TypeError('水印图片填充的实际尺寸与资源声明不一致。')
    }
    if (watermark.type === 'image' && watermark.config.image!.url) {
      const url = watermark.config.image!.url
      image = paintImages.get(url) ?? await decodeSheetImageSource(url, options.signal)
      const resource = watermark.config.image!.resource
      if (resource && (image.naturalWidth !== resource.width || image.naturalHeight !== resource.height)) throw new TypeError('水印图片的实际尺寸与资源声明不一致。')
    }
    else await waitForFonts(watermark, user, options.signal)
    current()
    const rich = watermark.type === 'text' ? watermark.config.text?.richText : undefined
    let richTextLayout: SheetWatermarkRichTextLayout | undefined
    if (rich) {
      const preparation = new DocumentTextPreparation(undefined, textCacheBytes, options), base = createTextMeasurer(document, true)
      try {
        richTextLayout = await preparation.layout((measurer, scheduling) => layoutSheetWatermarkRichTextCooperatively(rich, measurer, scheduling), base,
          { documentId: 'watermark-text', modelRevision: 0, signal: options.signal, isCurrent: () => options.current?.() !== false })
      } finally { preparation.dispose(); base.dispose?.() }
    }
    current()
    tile = await createSheetWatermarkRasterTileAsync(watermark, { computeClientFactory: options.computeClientFactory, image, user, maxPixels, richTextLayout, maxWorkingBytes: canvasWorkingBytes, signal: options.signal,
      imageSource: resource => paintImages.get(resource.source) })
    current()
    transferred = true
    return { watermark, tile: tile ?? { canvas: canvasFor(1, 1, 1, { maxPixels }), width: 1, height: 1, offsetX: config.x, offsetY: config.y, repeat: false } }
  } finally { if (image) image.src = ''; for (const image of paintImages.values()) image.src = ''; if (!transferred && tile) tile.canvas.width = tile.canvas.height = 1 }
}

/** Print surfaces borrow the prepared Canvas tile directly and own its release. */
export async function prepareSheetWatermarkRasterTile(watermark: SheetWatermarkModel, options: SheetWatermarkOfficeOptions = {}): Promise<{ watermark: SheetWatermarkModel; tile: SheetWatermarkRasterTile }> {
  return prepareRaster(watermark, options)
}

/** The export candidate owns the normalized configuration and a PNG derived
 * from the very same transparent tile used by the two Canvas backends. */
export async function prepareSheetWatermarkOfficeTile(watermark: SheetWatermarkModel, options: SheetWatermarkOfficeOptions = {}): Promise<{ watermark: SheetWatermarkModel; tile: SheetWatermarkOfficeTile }> {
  const prepared = await prepareRaster(watermark, options)
  try {
    await new Promise<void>(resolve => globalThis.setTimeout(resolve, 0))
    if (options.signal?.aborted || options.current && !options.current()) throw new DOMException('水印导出已取消。', 'AbortError')
    const { canvas, ...geometry } = prepared.tile, source = canvas.toDataURL('image/png')
    if (!source.startsWith('data:image/png;base64,')) throw new Error('SHEET_WATERMARK_CANVAS: 无法生成水印PNG。')
    const encoded = source.slice('data:image/png;base64,'.length), padding = encoded.endsWith('==') ? 2 : encoded.endsWith('=') ? 1 : 0
    if (!encoded.length || encoded.length % 4 || !/^[A-Za-z0-9+/]+={0,2}$/.test(encoded)) throw new Error('SHEET_WATERMARK_CANVAS: 水印PNG编码无效。')
    if (encoded.length / 4 * 3 - padding > SHEET_WATERMARK_OFFICE_MAX_PNG_BYTES) limit('水印PNG超过8MiB Office媒体预算。')
    return { watermark: prepared.watermark, tile: { ...geometry, source } }
  } finally { prepared.tile.canvas.width = prepared.tile.canvas.height = 1 }
}

/** An editor owns its raster, decode and cancellation lifetime. No Canvas or
 * image handle enters model data; viewport changes never move the phase. */
export class SheetWatermarkRenderCache {
  private signature = ''; private controller?: AbortController; private tile?: SheetWatermarkRasterTile; private viewport?: HTMLCanvasElement
  private viewportKey = ''; private generation = 0; private disposed = false; private error = ''; private viewportError = false
  private changed: () => void;
  private failed: (message: string) => void;
  private readonly workers: DocumentTextWorkerFactories
  constructor(changed: () => void, failed: (message: string) => void = () => {}, workers: DocumentTextWorkerFactories = {}) {
    this.workers = workers

    this.changed = changed; this.failed = failed;
  }
  get version(): number { return this.generation }
  sync(model?: SheetWatermarkModel | null, user?: SheetWatermarkUser): void {
    if (this.disposed) return
    const signature = JSON.stringify([model ?? null, user ?? null])
    if (signature === this.signature) return
    this.signature = signature; this.controller?.abort(); this.release(); this.error = ''; this.generation++; this.changed()
    if (!model) return
    const controller = this.controller = new AbortController(), current = () => !this.disposed && this.controller === controller && !controller.signal.aborted
    void prepareRaster(model, { ...this.workers, signal: controller.signal, current, user }).then(prepared => {
      if (!current()) { prepared.tile.canvas.width = prepared.tile.canvas.height = 1; return }
      this.tile = prepared.tile; this.viewportKey = ''; this.generation++; this.changed()
    }).catch((reason: unknown) => { if (current()) { this.error = reason instanceof Error ? reason.message : '水印显示失败。'; this.failed(this.error); this.changed() } })
  }
  source(width: number, height: number): CanvasImageSource | undefined {
    if (this.disposed || !this.tile || this.error || width <= 0 || height <= 0) return undefined
    const pixelRatio = typeof devicePixelRatio === 'number' && Number.isFinite(devicePixelRatio) ? Math.max(1, Math.min(4, devicePixelRatio)) : 1
    const key = `${width}/${height}/${pixelRatio}`
    if (this.viewport && this.viewportKey === key) return this.viewport
    try {
      const canvas = this.viewport ??= document.createElement('canvas')
      paintSheetWatermarkViewport(canvas, this.tile, width, height, pixelRatio)
      this.viewportKey = key; this.generation++
      if (this.viewportError) { this.viewportError = false; this.failed('') }
      return canvas
    } catch (reason: unknown) {
      this.viewportKey = ''; this.viewportError = true; this.failed(reason instanceof Error ? reason.message : '水印绘制失败。'); return undefined
    }
  }
  /** Independent output canvas: acquiring a screenshot cannot resize the live
   * editor's borrowed viewport or invalidate an in-flight GPU upload. */
  capture(width: number, height: number, pixelRatio = 1): HTMLCanvasElement | undefined {
    if (this.disposed || !this.tile || this.error || width <= 0 || height <= 0) return undefined
    const canvas = document.createElement('canvas')
    try { paintSheetWatermarkViewport(canvas, this.tile, width, height, pixelRatio); return canvas }
    catch (error) { canvas.width = canvas.height = 1; throw error }
  }
  private release(): void {
    if (this.tile) { this.tile.canvas.width = this.tile.canvas.height = 1; this.tile = undefined }
    if (this.viewport) { this.viewport.width = this.viewport.height = 1; this.viewport = undefined }
    this.viewportKey = ''; this.viewportError = false
  }
  clear(): void { this.controller?.abort(); this.controller = undefined; this.signature = ''; this.release(); this.generation++ }
  dispose(): void { this.disposed = true; this.controller?.abort(); this.controller = undefined; this.release() }
}
