import type { LayoutLine, LayoutRect } from './document-layout-types'
import type { DocumentBlockContentMeasurement } from './document-block-measurement'
import type { TableVerticalInterval } from './document-table-measurement'

const EPSILON = 1e-6

/** ObjectRelativeFromV.PAGE and MARGIN belong to the cell page, independent
 * of the alignment delta applied to paragraph and line positions. */
export function fixedCellAnchor(placement: { wrappingStyle?: string; positionV?: { relativeFrom?: number } }): boolean {
  const from = placement.positionV?.relativeFrom
  return (placement.wrappingStyle ?? 'inline') !== 'inline' && (from === 0 || from === 3)
}

/** Called only for translated lines owned by the aligned cell itself. */
export function alignCellDrawings(line: LayoutLine, offset: number, horizontalOffset = 0): void {
  if (!offset && !horizontalOffset) return
  const compensate = (origin: { dx: number; dy: number }) =>
    ({ dx: origin.dx - horizontalOffset, dy: origin.dy - offset })
  for (const glyph of line.glyphs) {
    const { shapeAtom: shape, chartAtom: chart, imageAtom: image } = glyph
    if (shape?.origin && fixedCellAnchor(shape.group?.placement ?? shape.shape.placement)) {
      glyph.shapeAtom = { ...shape, origin: compensate(shape.origin) }
    }
    if (chart?.origin && fixedCellAnchor(chart.group?.placement ?? chart.chart.placement)) {
      glyph.chartAtom = { ...chart, origin: compensate(chart.origin) }
    }
    if (image?.origin && fixedCellAnchor(image.group?.placement ?? image.image)) {
      glyph.imageAtom = { ...image, origin: compensate(image.origin) }
    }
  }
}

export function intersectDocumentRect(a: LayoutRect, b: LayoutRect): LayoutRect {
  const x = Math.max(a.x, b.x), y = Math.max(a.y, b.y)
  return { x, y, width: Math.max(0, Math.min(a.x + a.width, b.x + b.width) - x),
    height: Math.max(0, Math.min(a.y + a.height, b.y + b.height) - y) }
}
export function translateDocumentLine(line: LayoutLine, dx: number, dy: number): LayoutLine {
  return { ...line, x: line.x + dx, y: line.y + dy, baseline: line.baseline + dy,
    ...(line.tabBars ? { tabBars: line.tabBars.map(position => position + dx) } : {}),
    ...(line.clip ? { clip: translateDocumentRect(line.clip, dx, dy) } : {}),
    ...(line.markerStyle ? { markerStyle: { ...line.markerStyle, x: line.markerStyle.x + dx } } : {}),
    ...(line.codeBlock ? { codeBlock: { ...line.codeBlock,
      ...(line.codeBlock.gutterX === undefined ? {} : { gutterX: line.codeBlock.gutterX + dx }),
      ...(line.codeBlock.gutterClip ? { gutterClip: translateDocumentRect(line.codeBlock.gutterClip, dx, dy) } : {}) } } : {}),
    glyphs: line.glyphs.map(glyph => ({ ...glyph, x: glyph.x + dx, y: glyph.y + dy })) }
}
export function translateDocumentRect<T extends LayoutRect>(rect: T, dx: number, dy: number): T {
  return { ...rect, x: rect.x + dx, y: rect.y + dy }
}

export const documentTableSoftKeep = (interval: TableVerticalInterval): boolean => interval.kind === 'row' || interval.kind === 'paragraph'

/** The zero-ink mark belongs to the following strip at an internal cut and
 * to the last strip at the cell's trailing clip edge. */
export function documentTableEndMarkAnchor(line: LayoutLine): number {
  if (!line.clip) return line.y
  return Math.max(line.clip.y, Math.min(line.y, line.clip.y + line.clip.height - EPSILON * 2))
}

interface PageSource {
  content: DocumentBlockContentMeasurement
  margin: { top: number; bottom: number }
  resumed?: boolean
}

/** Sibling cells contribute the maximum height at each page ordinal.
 * A nested row may propagate one marker per cell for the same physical
 * break. Keep all source ids, but charge that page only once. */
export function alignDocumentCellPages(group: PageSource[], maximum: number, origin = 0): void {
  const totals: number[] = []
  const plans = new Map<PageSource, number[]>()
  for (const source of group) {
    const { margin, content: cell, resumed } = source
    const cuts: number[] = []
    let previous = origin, part = 0
    for (const boundary of cell.pageBreaks ?? []) {
      if (boundary.at <= previous + EPSILON) continue
      const extent = boundary.at - previous + (part === 0 && resumed ? 0 : margin.top) + margin.bottom
      if (extent > maximum + EPSILON) return
      totals[part] = Math.max(totals[part] ?? 0, extent)
      previous = boundary.at
      cuts.push(previous)
      part++
    }
    if (cuts.length) plans.set(source, cuts)
    const tail = cell.height - previous + (part && resumed ? margin.top : 0)
    if (tail <= maximum + EPSILON) totals[part] = Math.max(totals[part] ?? 0, tail)
  }
  const starts = [origin]
  for (const height of totals) starts.push(starts.at(-1)! + height)
  for (const [{ content: cell, margin, resumed }, cuts] of plans) {
    const top = resumed ? 0 : margin.top
    const shifts = [0, ...cuts.map((at, index) => starts[index + 1]! - at + margin.top - top)]
    const ordinal = (at: number, ending = false) => {
      const limit = at + (ending ? -EPSILON : EPSILON)
      let low = 0, high = cuts.length
      while (low < high) {
        const mid = (low + high) >>> 1
        if (cuts[mid]! <= limit) low = mid + 1
        else high = mid
      }
      return low
    }
    const shiftAt = (at: number, ending = false) => shifts[ordinal(at, ending)]!
    // A frame crossing the break grows. A frame ending exactly at it keeps
    // its height. Text and bitmaps are translated without scaling the ink.
    const frame = <T extends Pick<LayoutRect, 'y' | 'height'>>(item: T): T => {
      const dy = shiftAt(item.y)
      const extra = item.height > EPSILON ? shiftAt(item.y + item.height, true) - dy : 0
      return { ...item, y: item.y + dy, height: item.height + extra }
    }
    const withClip = <T extends { clip?: LayoutRect }>(item: T, source: T): T =>
      source.clip ? { ...item, clip: frame(source.clip) } : item
    cell.lines = cell.lines.map(line => withClip(translateDocumentLine(line, 0, shiftAt(
      line.hiddenCellEndMark ? documentTableEndMarkAnchor(line) : line.y)), line))
    cell.images = cell.images.map(image => withClip(translateDocumentRect(image, 0, shiftAt(image.y)), image))
    cell.dividers = cell.dividers.map(rule => withClip(rule.vertical ? frame(rule)
      : translateDocumentRect(rule, 0, shiftAt(rule.y, rule.paragraphBorderSide === 'bottom')), rule))
    cell.containers = cell.containers.map(item => withClip(frame(item), item))
    cell.cells = cell.cells.map(item => withClip(frame(item), item))
    cell.tables = cell.tables.map(table => ({ ...withClip(frame(table), table), rows: table.rows.map(frame) }))
    cell.indivisible = cell.indivisible.map(interval => {
      const dy = shiftAt(interval.start)
      const endShift = documentTableSoftKeep(interval) ? shiftAt(interval.end, true) : dy
      return { ...interval, start: interval.start + dy, end: interval.end + endShift,
        ...(interval.firstLineEnd === undefined ? {} : { firstLineEnd: interval.firstLineEnd + shiftAt(interval.firstLineEnd, true) }) }
    })
    cell.height += shifts.at(-1)!
    cell.pageBreaks = cell.pageBreaks!.map(boundary => ({ ...boundary, at: starts[ordinal(boundary.at)]! - top }))
  }
}
