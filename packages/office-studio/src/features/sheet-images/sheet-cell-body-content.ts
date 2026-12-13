import { sheetBodyLinkTooltip, sheetBodyPictureLinks } from './sheet-cell-body-style.ts'
import type { SheetCellImage } from '../../domain/sheet-images.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import { sheetCellImageToPublicBody, sheetCellImagesFromPublicBody } from './sheet-image-public.ts'

export type SheetCellBodyAtom =
  | { kind: 'text'; text: string; start: number; end: number; textOffset: number }
  | { kind: 'image'; image: SheetCellImage; link?: { hyperlink: string; hyperlinkId?: string; hyperlinkTooltip?: string }; start: number; end: number; textOffset: number; width: number; height: number }
export interface SheetCellBodyContent { stream: string; text: string; atoms: SheetCellBodyAtom[]; images: SheetCellImage[] }
type CellBodySource = Pick<ExcelCellView, 'image' | 'metadata'> & { formula?: string | null }
const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const cache = new WeakMap<object, { image: CellBodySource['image']; content: SheetCellBodyContent | undefined }>()

/** The saved public body owns image order; its image sentinels are never collapsed into the first picture. */
export function sheetCellBodyContent(cell: CellBodySource | undefined): SheetCellBodyContent | undefined {
  if (!cell || cell.formula || !cell.metadata?.publicBody) return undefined
  const saved = record(cell.metadata.publicBody), cached = cache.get(saved)
  if (cached && cached.image === cell.image) return cached.content
  const body = sheetCellImageToPublicBody(cell), images = sheetCellImagesFromPublicBody(body)
  if (!images.length || !body) { cache.set(saved, { image: cell.image, content: undefined }); return undefined }
  const byId = new Map(images.map(image => [image.id, image])), drawings = record(body.drawings)
  const inner = record(body.body), rawStream = typeof inner.dataStream === 'string' ? inner.dataStream : ''
  let stream = rawStream.replace(/\r\n$/, ''), text = '', textOffset = 0
  const blocks = new Map<number, string>()
  const boundIds = new Set<string>()
  for (const raw of Array.isArray(inner.customBlocks) ? inner.customBlocks : []) {
    const block = record(raw)
    if (typeof block.blockId !== 'string' || !byId.has(block.blockId)) continue
    if (typeof block.startIndex !== 'number' || !Number.isSafeInteger(block.startIndex) || block.startIndex < 0
      || block.startIndex >= stream.length || stream[block.startIndex] !== '\u0008' || blocks.has(block.startIndex) || boundIds.has(block.blockId)) {
      throw new TypeError('单元格正文图片索引没有指向唯一的绘图字符。')
    }
    blocks.set(block.startIndex, block.blockId)
    boundIds.add(block.blockId)
  }
  // Legacy public snapshots can omit customBlocks. Project all unbound image slots in drawing order.
  const bound = new Set(blocks.values())
  for (const image of images) if (!bound.has(image.id)) { blocks.set(stream.length, image.id); stream += '\u0008' }
  const pictureLinks = sheetBodyPictureLinks(inner)
  const atoms: SheetCellBodyAtom[] = []
  let start = 0
  const appendText = (end: number) => {
    if (end <= start) return
    const value = stream.slice(start, end).replace(/\u0008/g, '')
    if (value) { atoms.push({ kind: 'text', text: value, start, end, textOffset }); text += value; textOffset += value.length }
  }
  for (let index = 0; index < stream.length; index++) {
    if (stream[index] !== '\u0008') continue
    appendText(index)
    const image = byId.get(blocks.get(index) ?? '')
    if (image) {
      const drawing = record(drawings[image.id]), transform = record(drawing.transform), size = record(record(drawing.docTransform).size)
      const extent = (value: unknown, fallback: number) => typeof value === 'number' && Number.isFinite(value) && value > 0 && value <= 100_000 ? value : fallback
      const range = pictureLinks.get(index), properties = record(range?.properties)
      const link = typeof properties.url === 'string' ? { hyperlink: properties.url,
        ...(typeof range?.rangeId === 'string' ? { hyperlinkId: range.rangeId } : {}),
        ...(sheetBodyLinkTooltip(properties) !== undefined ? { hyperlinkTooltip: sheetBodyLinkTooltip(properties) } : {}) } : undefined
      atoms.push({ kind: 'image', image, ...(link ? { link } : {}), start: index, end: index + 1, textOffset,
        width: extent(transform.width ?? size.width, image.resource.width), height: extent(transform.height ?? size.height, image.resource.height) })
    }
    start = index + 1
  }
  appendText(stream.length)
  const content = { stream, text, atoms, images }
  cache.set(saved, { image: cell.image, content })
  return content
}

/** Visibility belongs to an occurrence, even when several pictures share a decoded resource. */
export function isSheetCellImageVisible(image: SheetCellImage | null | undefined): image is SheetCellImage {
  return !!image && record(image.metadata?.publicDrawing).visible !== false
}

/** Resource consumers include every authored body picture; formula presentations retain their own single-image contract. */
export function authoredSheetCellImages(cell: CellBodySource | undefined): SheetCellImage[] {
  const content = sheetCellBodyContent(cell)
  return content?.images ?? (cell?.image ? [cell.image] : [])
}
