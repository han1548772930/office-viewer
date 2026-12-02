import type { SheetWatermarkRichText, SheetWatermarkTextRun } from '../../domain/sheet-watermark.ts'
import type { DrawingAffineMatrix } from '../../domain/drawing-affine.ts'
import type { DocumentRun } from '../document/model/document-model.ts'
import type { LayoutLine, LayoutMeasurer, DocumentPaginationProgress } from '../document/layout/document-layout-types.ts'
import { completeDocumentLayout } from '../document/layout/document-layout-types.ts'
import { paragraphLineHeight, positionLine, wrapRunSteps, type RawLine } from '../document/layout/document-text-layout.ts'
import type { DocumentLayoutScheduling } from '../document/layout/document-layout.ts'
import { chartSolidColorOpacity } from '../charts/chart-color.ts'
import { normalizeSheetWatermarkRichText } from './sheet-watermark-rich-text-model.ts'
import type { DocumentCodeTabGrid } from '../document/code-blocks/document-code-tabs.ts'
import { documentCodeDecimalFormat } from '../document/code-blocks/document-code-decimal.ts'
import { documentRtlBidiText } from '../document/layout/document-bidi-line.ts'
import { sheetShapeTextLeftToRightLines, sheetShapeTextVertical, sheetShapeTextWritingMeasurer } from '../sheet-shapes/sheet-shape-text-writing.ts'

export interface SheetWatermarkRichTextLayout {
  lines: LayoutLine[]; colors: Map<string, string>; scaleX: number; scaleY: number
  offsetX: number; offsetY: number; width: number; height: number; innerWidth: number; innerHeight: number
  flowWidth: number; flowHeight: number; columnWidth: number
  sourceKey: string; runStyles: Map<string, SheetWatermarkTextRun>; glyphTransforms: Map<LayoutLine['glyphs'][number], DrawingAffineMatrix>
}
export { paintSheetWatermarkRichText, sheetWatermarkRichTextBounds } from './sheet-watermark-rich-text-paint.ts'
interface PreparedLine { raw: RawLine; paragraph: SheetWatermarkRichText['paragraphs'][number]; paragraphIndex: number; index: number; last: boolean; before: number; after: number; height: number }
interface FlowLine extends PreparedLine { column: number; y: number }
function shift(line: LayoutLine, x: number, y: number): void {
  line.x += x; line.y += y; line.baseline += y
  for (const glyph of line.glyphs) { glyph.x += x; glyph.y += y }
  if (line.tabBars) line.tabBars = line.tabBars.map(value => value + x)
  if (line.markerStyle) line.markerStyle.x += x
}
/** Only the textbox host's flow axes, columns and fit adapt. Paragraph shaping,
 * source UTF-16 ranges, bidi, wrapping and baselines use ordinary Docs. */
function* steps(value: SheetWatermarkRichText, measurer: LayoutMeasurer): Generator<DocumentPaginationProgress, SheetWatermarkRichTextLayout> {
  value = normalizeSheetWatermarkRichText(value)
  const sourceKey = JSON.stringify(value), vertical = sheetShapeTextVertical(value.direction), count = value.columnCount ?? 1, spacing = value.columnSpacing ?? 0
  let innerWidth = value.width - value.marginLeft - value.marginRight, innerHeight = value.height - value.marginTop - value.marginBottom
  let flowWidth = vertical ? innerHeight : innerWidth, flowHeight = vertical ? innerWidth : innerHeight, columnWidth = (flowWidth - spacing * (count - 1)) / count
  const writing = sheetShapeTextWritingMeasurer(value.direction, measurer), colors = new Map<string, string>(), runStyles = new Map<string, SheetWatermarkTextRun>()
  let prepared: PreparedLine[] = [], flow: FlowLine[] = [], used: number[] = [], naturalWidth = 1, naturalHeight = 1
  let fontScale = value.fontScale ?? 1, remainingScale = 1
  const lineHeightFor = (fontHeight: number, paragraph: SheetWatermarkRichText['paragraphs'][number]) =>
    Math.max(.01, paragraphLineHeight(fontHeight, { ...paragraph, indent: 0 }) * (1 - (value.lineSpacingReduction ?? 0)))
  const arrange = () => {
    const result: FlowLine[] = [], heights = Array<number>(count).fill(0); let column = 0, y = 0
    for (const entry of prepared) {
      y += entry.before
      if (column < count - 1 && y > 0 && y + entry.height > flowHeight + 1e-7 && heights[column]! > 0) { column++; y = 0 }
      result.push({ ...entry, column, y }); y += entry.height + entry.after; heights[column] = y
    }
    return { result, heights }
  }
  // Normal-autofit rewraps reduced fonts through the same Docs engine.
  for (let pass = 0; pass < 8; pass++) {
    prepared = []; naturalWidth = 1; let glyphs = 0
    for (let paragraphIndex = 0; paragraphIndex < value.paragraphs.length; paragraphIndex++) {
      const paragraph = value.paragraphs[paragraphIndex]!, runs: DocumentRun[] = paragraph.runs.map((run, runIndex) => {
        const id = `watermark:${paragraphIndex}:${runIndex}`; colors.set(id, run.paint ? run.color : chartSolidColorOpacity(run.color, run.opacity)); runStyles.set(id, run)
        return { id, text: run.text, fontSize: run.fontSize * .75 * fontScale, fontFamily: run.fontFamily, color: run.color,
          bold: run.bold, italic: run.italic, underline: run.underline, strike: run.strike, verticalAlign: run.verticalAlign }
      })
      const overrides = new Map(runs.map((run, index) => [run.id, paragraph.runs[index]!.rightToLeft]))
      const rtlSpans: Array<{ start: number; end: number }> = []; let textOffset = 0
      for (const run of runs) { if (run.text.length && overrides.get(run.id)) rtlSpans.push({ start: textOffset, end: textOffset + run.text.length }); textOffset += run.text.length }
      const bidiText = documentRtlBidiText(runs.map(run => run.text).join(''), rtlSpans)
      const rtl = (measurer.bidi?.(bidiText, paragraph.direction)?.paragraphLevel ?? (paragraph.direction === 'rtl' ? 1 : 0)) % 2 === 1
      const stops = paragraph.tabStops ?? [], defaultStep = paragraph.defaultTabSize ?? 48
      const tabGrid: DocumentCodeTabGrid = { stepPx: defaultStep, defaultStepPx: defaultStep, direction: rtl ? 'rtl' : 'ltr',
        nativeStops: stops.flatMap(stop => stop.align === 'bar' ? [] : [{ positionPx: stop.position, alignment: stop.align, leader: stop.leader }]),
        stopsPx: stops.filter(stop => stop.align !== 'bar').map(stop => stop.position), barsPx: stops.filter(stop => stop.align === 'bar').map(stop => stop.position),
        ...(stops.some(stop => stop.align === 'decimal') ? { decimal: documentCodeDecimalFormat() } : {}) }
      const lineWidth = (line: number) => Math.max(.01, columnWidth - paragraph.indentStart - paragraph.indentEnd - (line === 0 ? paragraph.indentFirstLine : 0))
      const raw = yield* wrapRunSteps(runs, lineWidth, writing.measurer, true, runs[0] ? runs[0].fontSize * 4 / 3 : 16,
        undefined, undefined, { direction: paragraph.direction, softWrap: value.wrap, minimumRunFontPoints: .000001,
          runRightToLeft: run => overrides.get(run.id), tabSize: 4, codeTabGrid: tabGrid,
          tabOriginPx: line => paragraph.indentStart + (line === 0 ? paragraph.indentFirstLine : 0) })
      glyphs += raw.reduce((count, line) => count + line.glyphs.length, 0)
      if (glyphs > 32_768 || prepared.length + raw.length > 32_768) throw new RangeError('SHEET_WATERMARK_RASTER_LIMIT: 分段水印布局超过字形或行预算。')
      for (let index = 0; index < raw.length; index++) {
        const line = raw[index]!, last = index === raw.length - 1
        prepared.push({ raw: line, paragraph, paragraphIndex, index, last, height: lineHeightFor(line.fontHeight, paragraph),
          before: index === 0 && (paragraphIndex > 0 || value.firstLastParagraphSpacing) ? paragraph.spaceBefore : 0,
          after: last && (paragraphIndex < value.paragraphs.length - 1 || value.firstLastParagraphSpacing) ? paragraph.spaceAfter : 0 })
        naturalWidth = Math.max(naturalWidth, line.width + paragraph.indentStart + paragraph.indentEnd + (index === 0 ? paragraph.indentFirstLine : 0))
      }
      yield { phase: 'paragraph-text', completed: paragraphIndex + 1, total: value.paragraphs.length }
    }
    const arranged = arrange(); flow = arranged.result; used = arranged.heights; naturalHeight = Math.max(.01, ...used)
    remainingScale = Math.min(1, columnWidth / naturalWidth, flowHeight / naturalHeight)
    if (value.fit !== 'shrink' || remainingScale >= 1 - 1e-7 || pass === 7) break
    fontScale *= remainingScale
  }
  if (value.fit === 'resize') {
    flowWidth = Math.max(flowWidth, naturalWidth * count + spacing * (count - 1)); flowHeight = Math.max(flowHeight, naturalHeight)
    columnWidth = (flowWidth - spacing * (count - 1)) / count
    const arranged = arrange(); flow = arranged.result; used = arranged.heights; naturalHeight = Math.max(.01, ...used)
  }
  const contentWidth = count === 1 ? naturalWidth : Math.max(1, ...flow.map(entry => entry.column * (columnWidth + spacing) + entry.raw.width + entry.paragraph.indentStart + entry.paragraph.indentEnd)),
    scaleX = value.fit === 'box' ? flowWidth / contentWidth : value.fit === 'shrink' ? remainingScale : 1,
    scaleY = value.fit === 'box' ? flowHeight / naturalHeight : value.fit === 'shrink' ? remainingScale : 1
  const spare = used.map(height => Math.max(0, flowHeight / scaleY - height)), offsetY = count === 1 ? value.anchor === 'center' ? spare[0]! / 2 * scaleY : value.anchor === 'bottom' ? spare[0]! * scaleY : 0 : 0
  const lines: LayoutLine[] = [], columns: LayoutLine[][] = Array.from({ length: count }, () => [])
  for (const entry of flow) {
    const paragraph = entry.paragraph, first = entry.index === 0 ? paragraph.indentFirstLine : 0, rtl = (entry.raw.bidiBaseLevel ?? 0) % 2 === 1,
      physicalColumn = value.rightToLeftColumns ? count - 1 - entry.column : entry.column,
      x = physicalColumn * (columnWidth + spacing) + (rtl ? paragraph.indentEnd : paragraph.indentStart + first),
      lineExtent = Math.max(.01, (value.fit === 'box' && count === 1 ? naturalWidth : columnWidth) - paragraph.indentStart - paragraph.indentEnd - first)
    const line = positionLine(entry.raw, { blockId: 'watermark' }, x, entry.y, lineExtent, entry.height, 0, paragraph.align, !entry.last)
    lines.push(line); columns[entry.column]!.push(line)
  }
  let offsetX = 0
  for (let column = 0; column < count; column++) {
    const list = columns[column]!, gap = value.anchor === 'justify' && list.length > 1 ? spare[column]! / (list.length - 1)
      : value.anchor === 'distributed' && list.length ? spare[column]! / list.length : 0
    for (let index = 0; index < list.length; index++) {
      let y = gap * index + (value.anchor === 'distributed' ? gap / 2 : 0)
      if (count > 1) y += value.anchor === 'center' ? spare[column]! / 2 : value.anchor === 'bottom' ? spare[column]! : 0
      shift(list[index]!, 0, y)
    }
    if (value.anchorCenter && list.some(line => line.glyphs.length)) {
      const left = Math.min(...list.flatMap(line => line.glyphs.map(glyph => glyph.x))), right = Math.max(...list.flatMap(line => line.glyphs.map(glyph => glyph.x + glyph.width))),
        physicalColumn = value.rightToLeftColumns ? count - 1 - column : column,
        x = physicalColumn * (columnWidth + spacing) + columnWidth / 2 - (left + right) / 2
      if (count === 1) offsetX = x * scaleX
      else for (const line of list) shift(line, x, 0)
    }
  }
  if (sheetShapeTextLeftToRightLines(value.direction)) for (const line of lines) shift(line, 0, flowHeight / scaleY - 2 * line.y - line.height - 2 * offsetY / scaleY)
  const glyphTransforms = new Map<LayoutLine['glyphs'][number], DrawingAffineMatrix>()
  for (const line of lines) for (const glyph of line.glyphs) { const matrix = writing.glyphTransform(glyph, line); if (matrix) glyphTransforms.set(glyph, matrix) }
  innerWidth = vertical ? flowHeight : flowWidth; innerHeight = vertical ? flowWidth : flowHeight
  return { lines, colors, runStyles, glyphTransforms, scaleX, scaleY, offsetX, offsetY, width: innerWidth + value.marginLeft + value.marginRight,
    height: innerHeight + value.marginTop + value.marginBottom, innerWidth, innerHeight, flowWidth, flowHeight, columnWidth, sourceKey }
}
export function assertSheetWatermarkRichTextLayout(author: SheetWatermarkRichText, layout: SheetWatermarkRichTextLayout): void {
  if (JSON.stringify(normalizeSheetWatermarkRichText(author)) !== layout.sourceKey) throw new Error('SHEET_WATERMARK_STALE_TEXT_LAYOUT: 分段水印布局与当前作者配置不匹配。')
}
export function layoutSheetWatermarkRichText(value: SheetWatermarkRichText, measurer: LayoutMeasurer): SheetWatermarkRichTextLayout { return completeDocumentLayout(steps(value, measurer)) }
export async function layoutSheetWatermarkRichTextCooperatively(value: SheetWatermarkRichText, measurer: LayoutMeasurer, scheduling: DocumentLayoutScheduling): Promise<SheetWatermarkRichTextLayout> {
  scheduling.checkCurrent(); const iterator = steps(value, measurer); let deadline = performance.now() + (scheduling.sliceBudgetMs ?? 8)
  for (let step = iterator.next(); ; step = iterator.next()) {
    if (step.done) { scheduling.checkCurrent(); return step.value }
    scheduling.onProgress?.(step.value)
    if (performance.now() >= deadline) { await new Promise<void>(resolve => setTimeout(resolve, 0)); scheduling.checkCurrent(); deadline = performance.now() + (scheduling.sliceBudgetMs ?? 8) }
  }
}
