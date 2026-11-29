import type { DocumentModel } from '../../domain/model.ts'
import type { SheetShapeText } from '../../domain/sheet-shapes.ts'
import { measureDocumentBlockCollections } from '../document/layout/document-block-measurement.ts'
import { measureDocumentTable } from '../document/layout/document-table-measurement.ts'
import { paragraphListMarkers } from '../document/model/document-lists.ts'
import type { LayoutMeasurer, LayoutLine } from '../document/layout/document-layout-types.ts'
import { sheetShapeTextBlocks } from './sheet-shape-text-model.ts'
import { SheetShapeError } from './sheet-shape-model.ts'

export interface SheetShapeTextLayout { lines: LayoutLine[]; width: number; height: number; contentWidth: number; contentHeight: number; scale: number; offsetX: number; offsetY: number; rotation: number; document?: DocumentModel }
/** Shared Docs block/text/table measurement, with a local shape coordinate
 * host. There is no second paragraph or list layout implementation. */
export function measureSheetShapeText(text: SheetShapeText, width: number, height: number, measurer: LayoutMeasurer): SheetShapeTextLayout {
  if (![width, height].every(value => Number.isFinite(value) && value > 0)) throw new SheetShapeError('SHEET_SHAPE_TEXT_RECT', '形状文字区域无效。')
  const padding = text.padding ?? { left: 4, top: 4, right: 4, bottom: 4 }, vertical = text.direction === 'vertical' || text.direction === 'vertical270',
    availableWidth = Math.max(1, (vertical ? height : width) - padding.left - padding.right), availableHeight = Math.max(1, (vertical ? width : height) - padding.top - padding.bottom),
    blocks = sheetShapeTextBlocks(text), measure = measureDocumentBlockCollections([blocks], { width: text.wrap === false ? 1e8 : availableWidth, markers: paragraphListMarkers(blocks), measurer, measureTable: measureDocumentTable, maximumObjectHeight: availableHeight })
  const contentWidth = measure.lines.reduce((value, line) => Math.max(value, line.glyphs.reduce((end, glyph) => Math.max(end, glyph.x + glyph.width), line.x)), 0),
    authoredScale = (text.fontScale ?? 100000) / 100000, shrink = text.autoFit === 'shrink' ? Math.min(1, availableHeight / Math.max(1, measure.height), availableWidth / Math.max(1, contentWidth)) : 1, scale = authoredScale * shrink,
    y = padding.top + (text.verticalAlign === 'middle' ? Math.max(0, (availableHeight - measure.height * scale) / 2) : text.verticalAlign === 'bottom' ? Math.max(0, availableHeight - measure.height * scale) : 0),
    x = padding.left + (text.wrap === false && text.align === 'center' ? (availableWidth - contentWidth * scale) / 2 : text.wrap === false && text.align === 'right' ? availableWidth - contentWidth * scale : 0)
  return { lines: measure.lines, width, height, contentWidth, contentHeight: measure.height, scale, offsetX: x, offsetY: y,
    rotation: text.direction === 'vertical' ? Math.PI / 2 : text.direction === 'vertical270' ? -Math.PI / 2 : 0, document: text.document }
}
export function drawSheetShapeText(context: CanvasRenderingContext2D, text: SheetShapeText, rect: { left: number; top: number; width: number; height: number },
  fill?: (context: CanvasRenderingContext2D, text: SheetShapeText, width: number, height: number) => string | CanvasGradient | CanvasPattern): SheetShapeTextLayout {
  const layout = measureSheetShapeText(text, rect.width, rect.height, { measure(content, font) { context.font = font; return context.measureText(content).width } })
  context.save(); context.translate(rect.left, rect.top)
  if (text.overflow !== 'overflow') { context.beginPath(); context.rect(0, 0, rect.width, rect.height); context.clip() }
  if (layout.rotation > 0) { context.translate(rect.width, 0); context.rotate(layout.rotation) }
  else if (layout.rotation < 0) { context.translate(0, rect.height); context.rotate(layout.rotation) }
  context.translate(layout.offsetX, layout.offsetY); context.scale(layout.scale, layout.scale)
  const stacked = ['stacked', 'eastAsianVertical', 'mongolianVertical', 'wordArtVerticalRtl'].includes(text.direction ?? ''), direction = text.direction === 'mongolianVertical' ? 1 : -1
  let column = 0, row = 0
  for (const line of layout.lines) {
    if (line.marker && line.markerStyle) { context.font = line.markerStyle.font; context.fillStyle = line.markerStyle.color ?? text.color ?? '#000000'; context.textBaseline = 'alphabetic'; context.fillText(line.marker, line.markerStyle.x, line.baseline) }
    for (const glyph of line.glyphs) {
      context.font = glyph.font; context.textBaseline = 'alphabetic'; context.fillStyle = fill ? fill(context, { ...text, color: glyph.run.color }, rect.width, rect.height) : glyph.run.color
      if (glyph.run.highlight) { context.save(); context.fillStyle = glyph.run.highlight; context.fillRect(glyph.x, line.y, glyph.width, line.height); context.restore() }
      const size = glyph.run.fontSize * 4 / 3
      let x = glyph.x, baseline = line.baseline
      if (stacked) {
        if ((row + 1) * size * 1.2 > Math.max(1, rect.height - layout.offsetY)) { column++; row = 0 }
        x = direction > 0 ? column * size * 1.2 : rect.width - layout.offsetX * 2 - (column + 1) * size * 1.2
        baseline = (row++ + 1) * size * 1.2
      }
      if (glyph.latex) {
        for (const primitive of glyph.latex.primitives) { if (primitive.kind === 'text') { context.save(); context.font = primitive.font; context.fillText(primitive.text, x + primitive.x, baseline - glyph.latex.baseline + primitive.y); context.restore() } }
      } else if (glyph.text !== '\t') context.fillText(glyph.text, x, baseline)
      if (glyph.run.underline || glyph.run.strike) {
        context.strokeStyle = glyph.run.color; context.lineWidth = Math.max(.5, size / 16)
        for (const y of [glyph.run.underline ? baseline + size * .08 : undefined, glyph.run.strike ? baseline - size * .3 : undefined]) if (y !== undefined) { context.beginPath(); context.moveTo(x, y); context.lineTo(x + glyph.width, y); context.stroke() }
      }
    }
    if (stacked) { column++; row = 0 }
  }
  context.restore(); return layout
}
