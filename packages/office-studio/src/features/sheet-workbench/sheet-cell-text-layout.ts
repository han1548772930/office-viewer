import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import { sheetCellShrinkToFit, sheetCellTextRotation, sheetCellWrapStrategy } from './sheet-cell-layout.ts'
import { sheetCellNumberValue, sheetCellStoredValueType } from './sheet-number-presentation.ts'
import { sheetFontScript } from './sheet-font-script.ts'

export interface SheetTextLine {
  text: string
  width: number
  /** Offsets in the original display string, including whitespace and explicit line breaks. */
  start: number
  end: number
  paragraphEnd: boolean
}
export interface SheetTextLayout {
  lines: SheetTextLine[]
  width: number
  height: number
  lineHeight: number
}
export interface SheetTextLayoutOptions {
  width: number
  lineHeight: number
  wrap: boolean
  measure: (text: string) => number
  /** Rich text uses exact source offsets; repeated words can have different fonts. */
  measureRange?: (text: string, start: number, end: number) => number
}
export type SheetTextMeasure = (text: string, font: string) => number
export interface SheetCellTextFontOverrides { bold?: boolean; italic?: boolean }
export interface SheetCellTextFont {
  font: string; fontSize: number; lineHeight: number
  originFontSize: number; baselineShift: number; ascent: number; descent: number
  stackedAscent: number; stackedDescent: number
}
export interface SheetCellTextLineMetrics { lineHeight: number; fontSize: number; originFontSize: number; ascent: number; descent: number }

/** Office font sizes are points; render/layout measurements are CSS pixels at the editor zoom. */
export function sheetCellTextFont(cell: ExcelCellView | undefined, zoom = 1, overrides: SheetCellTextFontOverrides = {}): SheetCellTextFont {
  const points = cell?.fontSize && Number.isFinite(cell.fontSize) && cell.fontSize > 0 ? cell.fontSize : 11
  const originFontSize = points * 4 / 3 * zoom, script = sheetFontScript(cell?.fontScript) ?? 'baseline'
  // Fixed Univer's font-cache fallback uses 0.6 script size, 0.4 superscript
  // offset and 0.141 subscript offset. Store points unchanged; scale only glyphs.
  const fontSize = originFontSize * (script === 'baseline' ? 1 : .6)
  const baselineShift = script === 'superscript' ? -originFontSize * .4 : script === 'subscript' ? originFontSize * .141 : 0
  const ascent = Math.max(originFontSize * .6, fontSize * .6 - baselineShift)
  const descent = Math.max(originFontSize * .6, fontSize * .6 + baselineShift)
  const stackedAscent = Math.max(originFontSize / 2, fontSize / 2 - baselineShift)
  const stackedDescent = Math.max(originFontSize / 2, fontSize / 2 + baselineShift)
  const prefix = `${overrides.italic ?? cell?.italic ? 'italic ' : ''}${overrides.bold ?? cell?.bold ? '600 ' : ''}`
  return { font: `${prefix}${fontSize}px ${cell?.fontFamily ?? 'Aptos, "Microsoft YaHei", sans-serif'}`, fontSize,
    lineHeight: ascent + descent, originFontSize, baselineShift, ascent, descent, stackedAscent, stackedDescent }
}

/** One normal-font baseline aligns mixed font sizes and retains the shifted glyph extents. */
export function sheetCellTextLineMetrics(fonts: readonly SheetCellTextFont[], fallback: SheetCellTextFont): SheetCellTextLineMetrics {
  const pieces = fonts.length ? fonts : [fallback]
  const originFontSize = pieces.reduce((maximum, piece) => Math.max(maximum, piece.originFontSize), 0)
  const fontSize = pieces.reduce((maximum, piece) => Math.max(maximum, piece.fontSize), 0)
  const ascent = pieces.reduce((maximum, piece) => Math.max(maximum, piece.ascent - (originFontSize - piece.originFontSize) * .3), originFontSize * .6)
  const descent = pieces.reduce((maximum, piece) => Math.max(maximum, piece.descent + (originFontSize - piece.originFontSize) * .3), originFontSize * .6)
  return { fontSize, originFontSize, ascent, descent, lineHeight: ascent + descent }
}

export function sheetCellTextIndent(cell: ExcelCellView | undefined, fontSize: number): number {
  return Math.max(0, Number.isFinite(cell?.indent) ? cell!.indent! : 0) * fontSize
}

export function rotatedSheetTextSize(width: number, height: number, degrees: number): { width: number; height: number } {
  const radians = degrees * Math.PI / 180, cosine = Math.abs(Math.cos(radians)), sine = Math.abs(Math.sin(radians))
  return { width: width * cosine + height * sine, height: width * sine + height * cosine }
}

let graphemeSegmenter: Intl.Segmenter | undefined
export function sheetTextGraphemes(text: string): Array<{ text: string; offset: number }> {
  if (typeof Intl.Segmenter === 'function') {
    graphemeSegmenter ??= new Intl.Segmenter(undefined, { granularity: 'grapheme' })
    return [...graphemeSegmenter.segment(text)].map(segment => ({ text: segment.segment, offset: segment.index }))
  }
  let offset = 0
  return Array.from(text, value => { const segment = { text: value, offset }; offset += value.length; return segment })
}

const closingPunctuation = /^[，。、；：！？）》」』】〕〉〗〙〛,.!?;:)\]}]/u
const openingPunctuation = /[（《「『【〔〈〖〘〚(\[{]$/u
const cjk = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}\p{Script=Hangul}]/u
function breakBetween(previous: string, next: string | undefined): boolean {
  if (!next || openingPunctuation.test(previous) || closingPunctuation.test(next)) return false
  return /[\s\-/]$/u.test(previous) || cjk.test(previous) || cjk.test(next)
}

function textParagraphs(text: string): Array<{ text: string; start: number }> {
  let offset = 0
  return text.split(/\r\n|\r|\n/u).map(value => {
    const paragraph = { text: value, start: offset }
    offset += value.length
    offset += text.slice(offset, offset + 2) === '\r\n' ? 2 : offset < text.length ? 1 : 0
    return paragraph
  })
}

/** Keep grapheme clusters and explicit paragraphs while breaking long words only when needed. */
export function layoutSheetCellText(text: string, options: SheetTextLayoutOptions): SheetTextLayout {
  const width = Math.max(0, options.width), lineHeight = Math.max(0, options.lineHeight)
  const lines: SheetTextLine[] = []
  const measure = (value: string, start: number) => {
    const measured = options.measureRange?.(value, start, start + value.length) ?? options.measure(value)
    return Number.isFinite(measured) ? Math.max(0, measured) : 0
  }
  for (const { text: paragraph, start: offset } of textParagraphs(text)) {
    const glyphs = options.wrap ? sheetTextGraphemes(paragraph) : []
    if (!options.wrap || !glyphs.length) lines.push({ text: paragraph, width: measure(paragraph, offset), start: offset, end: offset + paragraph.length, paragraphEnd: true })
    else {
      const breaks = glyphs.flatMap((glyph, index) => breakBetween(glyph.text, glyphs[index + 1]?.text) ? [index + 1] : [])
      const candidate = (start: number, end: number) => paragraph.slice(glyphs[start]!.offset, glyphs[end - 1]!.offset + glyphs[end - 1]!.text.length)
      const candidateWidth = (start: number, end: number) => measure(candidate(start, end), offset + glyphs[start]!.offset)
      const fitEnd = (start: number) => {
        let best = start + 1, upper = Math.min(glyphs.length, start + 2)
        if (candidateWidth(start, best) > width || best === glyphs.length) return best
        while (candidateWidth(start, upper) <= width) {
          best = upper
          if (upper === glyphs.length) return upper
          upper = Math.min(glyphs.length, start + (upper - start) * 2)
        }
        while (best + 1 < upper) {
          const middle = Math.floor((best + upper) / 2)
          if (candidateWidth(start, middle) <= width) best = middle
          else upper = middle
        }
        return best
      }
      let start = 0
      while (start < glyphs.length) {
        const end = fitEnd(start)
        let low = 0, high = breaks.length
        while (low < high) {
          const middle = (low + high) >>> 1
          if (breaks[middle]! <= end) low = middle + 1
          else high = middle
        }
        const lastBreak = breaks[low - 1] ?? start
        let boundary = end < glyphs.length && lastBreak > start ? lastBreak : end
        // A cluster wider than the column must still make progress; keep paired punctuation with it.
        if (boundary < glyphs.length && boundary === start + 1
          && (openingPunctuation.test(glyphs[boundary - 1]!.text) || closingPunctuation.test(glyphs[boundary]!.text))) boundary++
        const startOffset = glyphs[start]!.offset
        const endOffset = glyphs[boundary - 1]!.offset + glyphs[boundary - 1]!.text.length
        const value = paragraph.slice(startOffset, endOffset)
        lines.push({ text: value, width: measure(value, offset + startOffset), start: offset + startOffset, end: offset + endOffset, paragraphEnd: boundary === glyphs.length })
        start = boundary
      }
    }
  }
  return { lines, width: lines.reduce((maximum, line) => Math.max(maximum, line.width), 0), height: lines.length * lineHeight, lineHeight }
}

export interface SheetStackedTextColumn {
  glyphs: Array<{ text: string; start: number; end: number }>
  width: number
  height: number
}
export interface SheetStackedTextLayout { columns: SheetStackedTextColumn[]; width: number; height: number; lineHeight: number }

/** Stacked text uses one grapheme per row and separate columns for explicit breaks or height wrapping. */
export function layoutSheetStackedText(text: string, options: { height: number; lineHeight: number; wrap: boolean; measure: (text: string) => number;
  measureRange?: (text: string, start: number, end: number) => number;
  glyphHeight?: (start: number, end: number) => number }): SheetStackedTextLayout {
  const columns: SheetStackedTextColumn[] = [], lineHeight = Math.max(0, options.lineHeight)
  const glyphHeight = (start: number, end: number) => {
    const height = options.glyphHeight?.(start, end)
    return height !== undefined && Number.isFinite(height) && height > 0 ? height : lineHeight
  }
  const capacity = options.wrap && Number.isFinite(options.height) && lineHeight > 0 ? Math.max(1, Math.floor(Math.max(0, options.height) / lineHeight)) : Infinity
  for (const paragraph of textParagraphs(text)) {
    const glyphs = sheetTextGraphemes(paragraph.text).map(glyph => ({ text: glyph.text, start: paragraph.start + glyph.offset, end: paragraph.start + glyph.offset + glyph.text.length }))
    if (!glyphs.length) { columns.push({ glyphs: [], width: lineHeight, height: lineHeight }); continue }
    for (let offset = 0; offset < glyphs.length;) {
      let end = Math.min(glyphs.length, offset + capacity)
      if (options.glyphHeight) {
        let height = 0; end = offset
        while (end < glyphs.length) {
          const glyph = glyphs[end]!, nextHeight = glyphHeight(glyph.start, glyph.end)
          if (end > offset && options.wrap && height + nextHeight > Math.max(0, options.height)) break
          height += nextHeight; end++
        }
      }
      const column = glyphs.slice(offset, end)
      const width = column.reduce((maximum, glyph) => {
        const measured = options.measureRange?.(glyph.text, glyph.start, glyph.end) ?? options.measure(glyph.text)
        return Math.max(maximum, Number.isFinite(measured) ? Math.max(0, measured) : 0)
      }, 0)
      columns.push({ glyphs: column, width: Math.max(0, width), height: options.glyphHeight
        ? column.reduce((sum, glyph) => sum + glyphHeight(glyph.start, glyph.end), 0) : column.length * lineHeight })
      offset += column.length
    }
  }
  return { columns, width: columns.reduce((sum, column) => sum + column.width, 0), height: columns.reduce((maximum, column) => Math.max(maximum, column.height), 0), lineHeight }
}

/** Numeric and Boolean values, merged cells and full-width alignment never use horizontal overflow. */
export function canSheetCellTextOverflow(cell: ExcelCellView | undefined): boolean {
  if (!cell || cell.image || sheetCellWrapStrategy(cell) !== 'overflow' || sheetCellShrinkToFit(cell) || cell.align === 'justify' || sheetCellTextRotation(cell) === 'v') return false
  const value = sheetCellNumberValue(cell), type = sheetCellStoredValueType(cell)
  return typeof value !== 'number' && typeof value !== 'boolean' && type !== 'number' && type !== 'boolean'
}

export function isSheetCellCoverable(cell: ExcelCellView | undefined): boolean {
  return !cell || !cell.formula && !cell.sparkline && !cell.image && (cell.rawValue === undefined || cell.rawValue === null || cell.rawValue === '') && cell.value === ''
}
