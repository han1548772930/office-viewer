import { DocBlockType, DocWrapStyle } from '../../../domain/document-kinds'
import type { DocumentBlock } from '../../../domain/model'
import { documentHorizontalLineBorder, documentParagraphBorderBands } from '../model/document-horizontal-line'
import type { DocumentTextLayoutDisplay, LayoutImage, LayoutRect, LayoutMeasurer, LayoutNoteGlyphDisplay, LayoutPositionedNoteGlyphDisplay } from './document-layout-types'
import { imageForBlock, type DocumentImage } from '../model/document-model'
import type { DocumentParagraphDestinationFrame } from './document-section-flow'
import { positionDocumentImage, documentImageBox, documentImageObstacle, documentImageWrapBands, type DocumentImageObstacle } from './document-image-layout'
import { wrapRuns } from './document-text-layout'

/** Reuse the normal leading note glyph, without introducing a source run,
 * paragraph, line target or caret into a non-text block. */
export function measureDocumentNoteImageLabel(leading: LayoutNoteGlyphDisplay | undefined, measurer: LayoutMeasurer,
  bodyLabels?: readonly LayoutPositionedNoteGlyphDisplay[], available = Number.POSITIVE_INFINITY) {
  if (!leading?.label && !bodyLabels?.length) return undefined
  const line = wrapRuns([], Number.MAX_SAFE_INTEGER, measurer, false, undefined, undefined, { leading, bodyLabels })[0]
  if (!line) return undefined
  const raw = line.glyphs.filter(item => item.note?.role === 'bodyLabel')
  if (!raw.length) return undefined
  // Native markers are atomic. Keep the same marker IDs and glyph advances
  // in every row, including coincident source offsets and tracked markers.
  const rows: { width: number; glyphs: typeof raw }[] = []
  let widest = 0, rise = 0, drop = 0
  const vertical = (glyph: typeof raw[number]) => glyph.run.verticalAlign === 'superscript' ? -glyph.run.fontSize * 0.4
    : glyph.run.verticalAlign === 'subscript' ? glyph.run.fontSize * 0.2 : 0
  for (const glyph of raw) {
    let row = rows.at(-1)
    if (!row || row.width + glyph.width > available + 1e-6) {
      row = { width: 0, glyphs: [] }
      rows.push(row)
    }
    row.glyphs.push(glyph)
    row.width += glyph.width
    widest = Math.max(widest, row.width)
    rise = Math.max(rise, -vertical(glyph))
    drop = Math.max(drop, vertical(glyph))
  }
  const ascent = (line.ascent ?? line.fontHeight * 0.82) + rise
  const rowHeight = line.fontHeight + rise + drop
  const measure = (selected: typeof rows, width: number) => {
    const height = rowHeight * selected.length
    return { width, height, rows: selected.length,
      place(x: number, y: number, occupied: number): NonNullable<LayoutImage['noteBodyLabel']> {
        const labels = selected.flatMap((row, index) => {
          let left = x
          const top = y + occupied - height + index * rowHeight
          return row.glyphs.map(glyph => {
            const item = { glyph: { ...glyph, x: left, y: top, height: rowHeight }, baseline: top + ascent + vertical(glyph) }
            left += glyph.width
            return item
          })
        })
        return { ...labels[0]!, ...(labels.length > 1 ? { following: labels.slice(1) } : {}),
          ...(width > available + 1e-6 ? { clipWidth: Math.max(0, available) } : {}) }
      } }
  }
  return { ...measure(rows, widest), row(index: number) {
    const row = rows[index]!
    return { ...measure([row], row.width), count: row.glyphs.length }
  } }
}

type LabelGroup = NonNullable<ReturnType<typeof measureDocumentNoteImageLabel>>
type MeasuredLabel = Omit<LabelGroup, 'row'> | undefined

/** Keep ordinary groups intact. An over-height group can release complete
 * marker rows before its carrier. At least one row stays with the object. */
export function documentNoteLabelOverflows(block: DocumentBlock, label: LabelGroup | undefined, maximum: number): boolean {
  if (!label || label.rows < 2) return false
  const required = block.type === DocBlockType.Divider ? documentDividerMetrics(block, label.height).height
    : label.height + (block.type === DocBlockType.Image ? 1 : 0)
  return required > maximum + 1e-6
}

export function documentNoteLabelImageId(owner: { blockId?: string; src?: string; noteLabelImageId?: string }) {
  return 'src' in owner ? owner.blockId : owner.noteLabelImageId
}

/** A marker row must never collapse a picture into the minimum-width fallback.
 * Reserve a separate row if the label and the fitted picture cannot coexist. */
export function documentNotePictureMetrics(image: DocumentImage, width: number, maximum: number, label: MeasuredLabel) {
  const floated = (image.wrappingStyle ?? 'inline') !== 'inline'
  const full = documentImageBox(image, width, maximum)
  const stacked = !floated && !!label && (label.rows > 1 || label.width + full.width > width + 1e-6)
  const above = stacked ? label!.height : 0, labelWidth = floated || stacked ? 0 : label?.width ?? 0
  const box = stacked ? documentImageBox(image, width, Math.max(1, maximum - above)) : full
  const occupied = floated ? label?.height ?? 0 : stacked ? above + box.height : Math.max(box.height, label?.height ?? 0)
  return { box, floated, stacked, occupied, labelWidth, labelHeight: stacked ? above : occupied }
}

/** A marker group is already shaped. Find a band for the entire group
 * before translating each glyph relative to its carrier. */
export function documentNoteLabelBand(x: number, y: number, width: number, label: { width: number; height: number },
  obstacles: readonly DocumentImageObstacle[]) {
  const band = documentImageWrapBands({ x, y, width, height: label.height }, y, label.height, obstacles, label.width)[0]!
  return { x: band.x, y: band.y, width: band.width, height: band.y - y + label.height }
}

export function documentFloatingNoteLabel(image: DocumentImage, picture: LayoutImage | { x: number; y: number; width: number; height: number },
  x: number, y: number, width: number, label: NonNullable<MeasuredLabel>, obstacles: readonly DocumentImageObstacle[] = []) {
  const own = documentImageObstacle(picture, image)
  const band = documentNoteLabelBand(x, y, width, label, own ? [...obstacles, own] : obstacles)
  return { x: band.x, y: band.y, height: band.height }
}

export function documentInlineNotePictureBand(x: number, y: number, width: number,
  metrics: ReturnType<typeof documentNotePictureMetrics>, label: MeasuredLabel, obstacles: readonly DocumentImageObstacle[]) {
  if (!label || metrics.floated || !obstacles.length) return { x, y, width, height: metrics.occupied }
  return documentNoteLabelBand(x, y, width, { width: Math.max(label.width, metrics.labelWidth + metrics.box.width),
    height: metrics.occupied }, obstacles)
}

type NotePictureFrame = Parameters<typeof positionDocumentImage>
type NoteWrapFrame = { page: NotePictureFrame[1]; column: NotePictureFrame[2]; cursor: number; obstacles: readonly DocumentImageObstacle[] }

/** A following float consumes no line. Resolve it against the same destination
 * only while its anchor remains there after placing the marker. Never borrow
 * obstacles across an intervening paragraph, marker, break or host boundary. */
export function placeBeforeNoteFloats<T extends { occupied: number }>(blocks: readonly DocumentBlock[], index: number,
  display: DocumentTextLayoutDisplay | undefined, frame: NoteWrapFrame, after: number, maximum: number,
  place: (obstacles: readonly DocumentImageObstacle[]) => T, relativeHost = false, complete?: ReadonlySet<string>): T {
  let placed = place(frame.obstacles)
  const fixed: DocumentImageObstacle[] = []
  const moving: ((height: number) => DocumentImageObstacle)[] = []
  let spacing = after
  for (let next = index + 1; next < blocks.length; next++) {
    const block = blocks[next]!
    if (block.type !== DocBlockType.Image || complete?.has(block.id) || display?.leadingLabels?.has(block.id)
      || display?.positionedNoteLabels?.has(block.id) || block.style.pageBreakBefore || block.style.keepNext) break
    const image = imageForBlock(block)
    if (!image || image.wrappingStyle !== DocWrapStyle.WrapSquare && image.wrappingStyle !== DocWrapStyle.WrapTopAndBottom) break
    const anchorStart = frame.cursor + spacing + block.style.spaceBefore
    const fits = (height: number) => relativeHost || anchorStart + height + 1 <= frame.column.y + frame.column.height + 1e-6
    if (!fits(placed.occupied)) break
    spacing += block.style.spaceBefore + block.style.spaceAfter
    const box = documentImageBox(image, frame.column.width, maximum)
    const project = (height: number) => {
      const anchor = anchorStart + height
      const column = relativeHost ? { ...frame.column, height: Math.max(box.height,
        Number.isFinite(maximum) ? maximum : anchor + box.height) } : frame.column
      const page = relativeHost ? { ...column, content: column, pageNumber: 1 } : frame.page
      const position = positionDocumentImage(image, page, column, anchor, box)
      return documentImageObstacle({ ...position, ...box }, image)!
    }
    const vertical = image.positionV?.relativeFrom ?? 1
    const autoHeight = relativeHost && !Number.isFinite(maximum)
    if (vertical === 1 || vertical === 2 || autoHeight && (vertical > 3 || image.positionV?.align !== undefined
      || image.positionV?.percent !== undefined)) {
      moving.push(project)
      continue
    }
    // Keep even currently disjoint bands. A later absolute anchor can push
    // this carrier down to an earlier picture further down the same column.
    const obstacle = project(placed.occupied)
    fixed.push(obstacle)
    if (obstacle.y >= frame.cursor + placed.occupied - 1e-6 || obstacle.y + obstacle.height <= frame.cursor + 1e-6) continue
    const candidate = place([...frame.obstacles, ...fixed])
    if (!fits(candidate.occupied)) { fixed.pop(); break }
    placed = candidate
  }
  // Anchor-relative objects follow the final cursor. Side wraps can move a
  // marker horizontally. A vertical shift would also move its own obstacle.
  for (const project of moving) {
    const obstacle = project(placed.occupied)
    if (obstacle.y >= frame.cursor + placed.occupied - 1e-6 || obstacle.y + obstacle.height <= frame.cursor + 1e-6) continue
    const candidate = place([...frame.obstacles, ...fixed, obstacle])
    if (Math.abs(candidate.occupied - placed.occupied) > 1e-6) continue
    fixed.push(obstacle)
    placed = candidate
  }
  return placed
}

/** A speculative separator must use the same picture anchor and free bands
 * as the real append. The picture itself stays at its native float anchor. */
export function documentNotePicturePlacement(image: DocumentImage, frame: Pick<DocumentParagraphDestinationFrame, 'page' | 'column' | 'cursor' | 'obstacles'>,
  left: number, width: number, maximum: number, align: DocumentBlock['style']['align'], label: MeasuredLabel) {
  const metrics = documentNotePictureMetrics(image, width, maximum, label)
  const { box, floated, stacked, labelWidth } = metrics
  const band = documentInlineNotePictureBand(left, frame.cursor, width, metrics, label, frame.obstacles)
  const free = band.width - labelWidth - box.width
  const shift = align === 'center' ? free / 2 : align === 'right' ? free : 0
  const position = floated ? positionDocumentImage(image, frame.page, frame.column, frame.cursor, box)
    : { x: band.x + shift + labelWidth, y: band.y + (metrics.occupied - box.height) }
  const floatingLabel = floated && label ? documentFloatingNoteLabel(image, { ...position, ...box }, left, frame.cursor, width, label, frame.obstacles) : undefined
  return { position, box, occupied: floatingLabel?.height ?? band.height, labelHeight: metrics.labelHeight,
    labelX: floatingLabel?.x ?? band.x + (stacked ? 0 : shift), labelY: floatingLabel?.y ?? band.y }
}

type LabelOwner = Pick<LayoutImage, 'x' | 'y' | 'noteBodyLabel'>

/** Apply the local column edge after all page, table and image translations. */
export function documentNoteLabelClip(owner: LabelOwner, bounds: LayoutRect): LayoutRect {
  const label = owner.noteBodyLabel
  if (label?.clipWidth === undefined) return bounds
  if (label.vertical) {
    const top = owner.y + label.glyph.y + (label.vertical === 'up' ? label.glyph.height - label.clipWidth : 0)
    const y = Math.max(bounds.y, top)
    return { x: bounds.x, width: bounds.width, y,
      height: Math.max(0, Math.min(bounds.y + bounds.height, top + label.clipWidth) - y) }
  }
  const left = owner.x + label.glyph.x, x = Math.max(bounds.x, left)
  return { x, y: bounds.y, height: bounds.height,
    width: Math.max(0, Math.min(bounds.x + bounds.width, left + label.clipWidth) - x) }
}

export function documentNoteBlockLabels(owner: LabelOwner) {
  const first = owner.noteBodyLabel
  if (!first) return []
  return [first, ...(first.following ?? [])].map(({ glyph, baseline }) => ({
    glyph: { ...glyph, x: owner.x + glyph.x, y: owner.y + glyph.y },
    baseline: owner.y + (first.vertical ? glyph.y : 0) + baseline,
  }))
}

export function documentNoteBlockLabel(owner: LabelOwner) {
  return documentNoteBlockLabels(owner)[0]
}

export const documentNoteImageLabel = documentNoteBlockLabel

/** Preflight must reserve the same paragraph border and label as placement. */
export function documentDividerMetrics(block: DocumentBlock, labelHeight: number) {
  const border = documentHorizontalLineBorder(block), bands = documentParagraphBorderBands(border)
  const extent = bands.reduce((sum, width) => sum + width, 0)
  return { border, bands, height: labelHeight + Math.max(18 - labelHeight, border.padding * 2 + extent,
    block.metadata.noteSeparatorWidthFraction === undefined ? 0 : 18) }
}
