import type { DocumentBlock } from '../../../domain/model'
import { documentHorizontalLineBorder, documentParagraphBorderBands } from '../model/document-horizontal-line'
import type { LayoutImage, LayoutRect, LayoutMeasurer, LayoutNoteGlyphDisplay, LayoutPositionedNoteGlyphDisplay } from './document-layout-types'
import type { DocumentImage } from '../model/document-model'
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
  const rowHeight = line.fontHeight + rise + drop, height = rowHeight * rows.length
  return { width: widest, height, rows: rows.length,
    place(x: number, y: number, occupied: number): NonNullable<LayoutImage['noteBodyLabel']> {
      const labels = rows.flatMap((row, index) => {
        let left = x
        const top = y + occupied - height + index * rowHeight
        return row.glyphs.map(glyph => {
          const item = { glyph: { ...glyph, x: left, y: top, height: rowHeight }, baseline: top + ascent + vertical(glyph) }
          left += glyph.width
          return item
        })
      })
      // A marker is one shaped glyph even if its caption is wider than a
      // nested column. Clip the carrier's label, not the picture or source.
      return { ...labels[0]!, ...(labels.length > 1 ? { following: labels.slice(1) } : {}),
        ...(widest > available + 1e-6 ? { clipWidth: Math.max(0, available) } : {}) }
    } }
}

type MeasuredLabel = ReturnType<typeof measureDocumentNoteImageLabel>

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
  const left = owner.x + label.glyph.x, x = Math.max(bounds.x, left)
  return { x, y: bounds.y, height: bounds.height,
    width: Math.max(0, Math.min(bounds.x + bounds.width, left + label.clipWidth) - x) }
}

export function documentNoteBlockLabels(owner: LabelOwner) {
  const first = owner.noteBodyLabel
  if (!first) return []
  return [first, ...(first.following ?? [])].map(({ glyph, baseline }) => ({
    glyph: { ...glyph, x: owner.x + glyph.x, y: owner.y + glyph.y }, baseline: owner.y + baseline,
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
