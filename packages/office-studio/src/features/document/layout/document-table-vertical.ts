import { DocWrapStyle } from '../../../domain/document-kinds'
import type { LayoutContainerDecoration, LayoutDivider, LayoutImage, LayoutLine, LayoutRect, LayoutStoryLine } from './document-layout-types'
import { multiplyDrawingAffine, type DrawingAffineGeometry } from '../../../domain/drawing-affine'
import { alignCellDrawings } from './document-cell-pages'

/** Rotate an already projected inline drawing about its carrier. For groups
 * all members must share the same centre and scaled frame. */
export function verticalTableDrawingMatrix(line: LayoutStoryLine, origin: Pick<LayoutRect, 'x' | 'y'>,
  width: number, height: number, matrix: DrawingAffineGeometry['matrix']) {
  if (line.verticalBaseline == null) return matrix
  const { x, y } = origin
  return multiplyDrawingAffine(line.bottomToTop
    ? { a: 0, b: -1, c: 1, d: 0, e: x - y, f: y + width + x }
    : { a: 0, b: 1, c: -1, d: 0, e: x + height + y, f: y - x }, matrix)
}

/** Picture bullets are part of the first line's marker, with their own
 * physical rectangle and logical bitmap dimensions for painting. */
export function verticalTablePictureMarker(source: LayoutImage, right: number, top: number, clip: LayoutRect, shift: number, reverse = false): LayoutImage {
  const turn = reverse
    ? { a: 0, b: -1, c: 1, d: 0, e: 0, f: source.width }
    : { a: 0, b: 1, c: -1, d: 0, e: source.height, f: 0 }
  return { ...source, x: right - source.y - source.height, y: top + (reverse ? clip.height - source.x - source.width : source.x),
    width: source.height, height: source.width, paintWidth: source.paintWidth ?? source.width, paintHeight: source.paintHeight ?? source.height,
    ...(source.localGeometry ? { localGeometry: { ...source.localGeometry, matrix: multiplyDrawingAffine(turn, source.localGeometry.matrix) } } : {}),
    angle: (source.angle ?? 0) + (reverse ? -90 : 90), clip: { ...clip }, ...(shift ? { verticalCellAlignmentShift: shift } : {}) }
}

interface VerticalCellContent {
  lines: LayoutLine[]; images: LayoutImage[]; dividers: LayoutDivider[]; containers: LayoutContainerDecoration[]
}

/** Geometry remains relative to the carrier. Baselines stay logical so
 * raster and native text can use the same quarter turn as the picture. */
function verticalObjectLabels(image: Pick<LayoutImage, 'width' | 'height' | 'noteBodyLabel'>, fromLeft: boolean, reverse: boolean) {
  const label = image.noteBodyLabel!
  const turn = ({ glyph, baseline }: Pick<typeof label, 'glyph' | 'baseline'>) => ({
    glyph: { ...glyph, x: fromLeft ? glyph.y : image.height - glyph.y - glyph.height,
      y: reverse ? image.width - glyph.x - glyph.width : glyph.x, width: glyph.height, height: glyph.width },
    baseline: baseline - glyph.y,
  })
  return { ...label, ...turn(label), vertical: reverse ? 'up' as const : 'down' as const,
    following: label.following?.map(turn) }
}

/** Keep inline pictures attached to the projected text. Floating pictures
 * keep the separately measured position used by text wrapping. */
export function appendVerticalTableContent(source: VerticalCellContent, output: VerticalCellContent, clip: LayoutRect,
  direction: 'tbRlV' | 'btLr' | 'tbLrV', offset: number, borderClip?: LayoutRect) {
  const reverse = direction === 'btLr', fromLeft = direction !== 'tbRlV'
  const shift = fromLeft ? -offset : offset
  const right = (item: LayoutRect) => fromLeft
    ? clip.x + offset + 2 * item.y + item.height
    : clip.x + clip.width - offset
  const frameX = (start: number, length: number) => fromLeft
    ? clip.x + offset + start : clip.x + clip.width - offset - start - length
  const frameY = (start: number, length: number) => clip.y + (reverse ? clip.height - start - length : start)
  const tableCellId = source.lines[0]?.tableCellId ?? source.images[0]?.tableCellId ?? source.dividers[0]?.tableCellId
  const alignment = shift ? { tableCellId, verticalCellAlignmentShift: shift } : {}
  for (const divider of source.dividers) {
    if (divider.noteBodyLabel) {
      // A marker has a zero-width carrier. Preserve that non-painting
      // width and use its glyphs to determine the physical page interval.
      const label = divider.noteBodyLabel
      let extent = label.glyph.x + label.glyph.width
      for (const { glyph } of label.following ?? []) extent = Math.max(extent, glyph.x + glyph.width)
      const height = Math.min(extent, label.clipWidth ?? Infinity)
      output.dividers.push({ ...divider, ...alignment, tableCellId,
        x: frameX(divider.y, divider.height), y: frameY(divider.x, height),
        width: 0, height, clip: { ...clip },
        noteBodyLabel: verticalObjectLabels({ ...divider, width: height }, fromLeft, reverse) })
      continue
    }
    // Divider origins are stroke centres. Only the length changes the
    // origin when the corresponding axis is reversed.
    const { vertical, clip: _, ...rule } = divider
    output.dividers.push({ ...rule, ...alignment, x: frameX(rule.y, vertical ? rule.height : 0),
      y: frameY(rule.x, vertical ? 0 : rule.width), width: rule.height, height: rule.width,
      ...(!vertical ? { vertical: true as const } : {}), ...(borderClip ? { clip: { ...borderClip } } : {}) })
  }
  for (const frame of source.containers) {
    output.containers.push({ ...frame, ...alignment, cellDirection: direction, x: frameX(frame.y, frame.height), y: frameY(frame.x, frame.width),
      width: frame.height, height: frame.width, clip: { ...clip } })
  }
  const anchors = new Map<string, LayoutLine['glyphs'][number]>()
  for (const original of source.lines) {
    const line = verticalTableLine(original, right(original), clip.y, clip, reverse)
    if (shift) {
      line.verticalCellAlignmentShift = shift
      alignCellDrawings(line, 0, -shift)
    }
    for (const glyph of line.glyphs) if (glyph.imageAtom) anchors.set(glyph.imageAtom.imageId, glyph)
    output.lines.push(line)
  }
  for (const image of source.images) {
    // The alignment delta is horizontal after projection. Page and margin
    // anchors keep the unaligned position even when the row later splits.
    const fixed = image.fixedCellAnchor
    const placed = verticalTablePictureMarker(image, right(image) + (fixed ? shift : 0), clip.y, clip, fixed ? 0 : shift, reverse)
    if (image.noteBodyLabel) placed.noteBodyLabel = verticalObjectLabels(image, fromLeft, reverse)
    const glyph = image.anchor && image.wrappingStyle === DocWrapStyle.Inline && anchors.get(image.blockId)
    if (glyph) {
      placed.x = glyph.x
      placed.y = glyph.y
    }
    output.images.push(placed)
  }
}

/** Both directions are their own inverse when measured from the line origin. */
export function verticalTablePosition(line: LayoutStoryLine, advance: number) {
  return line.y + (line.bottomToTop ? line.height - advance : advance)
}

export function verticalTableAdvance(line: LayoutStoryLine, y: number) {
  return line.bottomToTop ? line.y + line.height - y : y - line.y
}

export function logicalTableBounds(line: LayoutStoryLine, box: LayoutRect) {
  return { x: line.x + verticalTableAdvance(line, line.bottomToTop ? box.y + box.height : box.y),
    y: line.y + (line.bottomToTop ? box.x - line.x : line.x + line.width - box.x - box.width),
    width: box.height, height: box.width }
}

/** Store physical rectangles so paging, clipping, scrolling and repeated
 * headers need only their usual translations. The baseline stays relative. */
export function verticalTableLine(source: LayoutLine, right: number, top: number, clip: LayoutRect, reverse = false): LayoutLine {
  const physical = (box: LayoutRect) => ({
    x: reverse ? right - 2 * source.y - source.height + box.y : right - box.y - box.height,
    y: top + (reverse ? clip.height - box.x - box.width : box.x), width: box.height, height: box.width,
  })
  const bounds = physical(source)
  if (reverse && bounds.height < 1) bounds.y -= 1 - bounds.height
  const verticalBaseline = source.baseline - source.y
  // Marker and bar positions are logical inline coordinates. Like the
  // reconstructed glyphs, they are relative to the translated line origin.
  const origin = bounds.x - source.x
  const glyphs = source.glyphs.map(glyph => {
    const result = { ...glyph, ...physical(glyph) }
    const project = (atom: { box: Pick<LayoutRect, 'width' | 'height'>; origin?: { dx: number; dy: number } }) => {
      const placed = physical({ x: glyph.x + atom.origin!.dx, y: glyph.y + atom.origin!.dy,
        width: atom.box.width, height: atom.box.height })
      return { dx: placed.x - result.x, dy: placed.y - result.y }
    }
    if (glyph.chartAtom?.origin) result.chartAtom = { ...glyph.chartAtom, origin: project(glyph.chartAtom) }
    if (glyph.imageAtom?.origin) result.imageAtom = { ...glyph.imageAtom, origin: project(glyph.imageAtom) }
    if (glyph.shapeAtom?.origin) {
      const atom = glyph.shapeAtom
      result.shapeAtom = { ...atom, origin: project(atom) }
      if (atom.reference) {
        const point = physical({ x: glyph.x + atom.reference.pageDx, y: glyph.y + atom.reference.paragraphDy,
          width: 0, height: 0 })
        result.shapeAtom.reference = { pageDx: point.x - result.x, paragraphDy: point.y - result.y }
      }
    }
    return result
  })
  return { ...source, ...bounds, height: Math.max(1, bounds.height), verticalBaseline, baseline: bounds.y + verticalBaseline,
    ...(reverse ? { bottomToTop: true } : {}),
    ...(source.markerStyle ? { markerStyle: { ...source.markerStyle, x: source.markerStyle.x + origin } } : {}),
    ...(source.tabBars ? { tabBars: source.tabBars.map(position => position + origin) } : {}),
    clip: { ...clip }, glyphs }
}

/** Reconstruct horizontal metrics at the translated top-left corner. The
 * physical clip is retained for the Canvas driver in scene coordinates. */
export function logicalTableLine(line: LayoutLine): LayoutLine
export function logicalTableLine(line: LayoutStoryLine): LayoutStoryLine
export function logicalTableLine(line: LayoutStoryLine): LayoutStoryLine {
  if (line.verticalBaseline == null) return line
  const { verticalBaseline, bottomToTop: _, ...source } = line
  return { ...source, width: line.height, height: line.width, baseline: line.y + verticalBaseline,
    glyphs: line.glyphs.map(glyph => ({ ...glyph, ...logicalTableBounds(line, glyph) })) }
}

export function verticalTableCaret(line: LayoutStoryLine, advance: number): LayoutRect {
  const clip = line.clip ?? line, thickness = Math.min(1.3, Math.max(0, clip.height))
  const inset = Math.min(2, Math.max(0, line.width - 1) / 2)
  return { x: line.x + inset, y: Math.max(clip.y, Math.min(verticalTablePosition(line, advance), clip.y + clip.height - thickness)),
    width: Math.max(0, line.width - 2 * inset), height: thickness }
}
