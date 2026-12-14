import type { LayoutImage, LayoutLine, LayoutRect, LayoutStoryLine } from './document-layout-types'

/** Picture bullets are part of the first line's marker, with their own
 * physical rectangle and logical bitmap dimensions for painting. */
export function verticalTablePictureMarker(source: LayoutImage, right: number, top: number, clip: LayoutRect, shift: number, reverse = false): LayoutImage {
  return { ...source, x: right - source.y - source.height, y: top + (reverse ? clip.height - source.x - source.width : source.x),
    width: source.height, height: source.width, paintWidth: source.width, paintHeight: source.height,
    angle: reverse ? -90 : 90, clip: { ...clip }, ...(shift ? { verticalCellAlignmentShift: shift } : {}) }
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
  return { ...source, ...bounds, height: Math.max(1, bounds.height), verticalBaseline, baseline: bounds.y + verticalBaseline,
    ...(reverse ? { bottomToTop: true } : {}),
    ...(source.markerStyle ? { markerStyle: { ...source.markerStyle, x: source.markerStyle.x + origin } } : {}),
    ...(source.tabBars ? { tabBars: source.tabBars.map(position => position + origin) } : {}),
    clip: { ...clip }, glyphs: source.glyphs.map(glyph => ({ ...glyph, ...physical(glyph) })) }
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
