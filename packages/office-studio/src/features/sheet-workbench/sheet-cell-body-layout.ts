import type { SheetCellImage } from '../../domain/sheet-images.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import { sheetCellBodyContent } from '../sheet-images/sheet-cell-body-content.ts'
import { sheetCellRichTextRunView } from './sheet-cell-rich-text-style.ts'
import { layoutSheetCellText, sheetCellTextFont, sheetCellTextLineMetrics, sheetTextGraphemes,
  type SheetCellTextFont, type SheetCellTextFontOverrides, type SheetTextMeasure } from './sheet-cell-text-layout.ts'

export interface SheetBodyTextFragment extends SheetCellTextFont {
  kind: 'text'; text: string; start: number; textOffset: number; width: number; height: number
  color?: string | null; underline?: boolean; strike?: boolean; hyperlink?: string | null; hyperlinkTooltip?: string
}
export interface SheetBodyImageFragment { kind: 'image'; image: SheetCellImage; start: number; textOffset: number; width: number; height: number }
export type SheetBodyFragment = SheetBodyTextFragment | SheetBodyImageFragment
export interface SheetCellBodyLayout {
  fragments: Array<SheetBodyFragment & { left: number; top: number }>
  width: number; height: number; lineCount: number
}
export interface SheetCellBodyLayoutOptions {
  width: number; height: number; wrap: boolean; stacked?: boolean; zoom?: number
  fontOverrides?: SheetCellTextFontOverrides; measure: SheetTextMeasure
}

/** Inline pictures take real space in the same paragraph breaker used by ordinary and rich cell text. */
export function layoutSheetCellBody(cell: ExcelCellView | undefined, options: SheetCellBodyLayoutOptions): SheetCellBodyLayout | undefined {
  const content = sheetCellBodyContent(cell)
  if (!content || !cell) return undefined
  const zoom = options.zoom ?? 1, base = sheetCellTextFont(cell, zoom, options.fontOverrides)
  const matchingRuns = cell.richText?.map(run => String(run.text ?? '')).join('') === content.text ? cell.richText : undefined
  let runOffset = 0
  const runs = matchingRuns?.flatMap(run => {
    const start = runOffset; runOffset += String(run.text).length
    return start === runOffset ? [] : [{ start, end: runOffset, run, view: sheetCellRichTextRunView(cell, run) }]
  }) ?? []
  let runIndex = 0
  const segments: Array<{ start: number; end: number; fragment: SheetBodyFragment; view?: ExcelCellView }> = []
  const widthOf = (value: string, font: string) => { const width = options.measure(value, font); return Number.isFinite(width) ? Math.max(0, width) : 0 }
  for (const atom of content.atoms) {
    if (atom.kind === 'image') {
      segments.push({ start: atom.start, end: atom.end, fragment: { kind: 'image', image: atom.image, start: atom.start,
        textOffset: atom.textOffset, width: atom.width * zoom, height: atom.height * zoom } })
      continue
    }
    for (const glyph of sheetTextGraphemes(atom.text)) {
      const offset = atom.textOffset + glyph.offset
      while (runIndex < runs.length - 1 && runs[runIndex]!.end <= offset) runIndex++
      const run = runs[runIndex], view = run && run.start <= offset && offset < run.end ? run.view : cell
      const font = sheetCellTextFont(view, zoom, options.fontOverrides), start = atom.start + glyph.offset
      const previous = segments.at(-1)
      if (!options.stacked && previous?.fragment.kind === 'text' && previous.view === view && previous.end === start) {
        previous.end += glyph.text.length; previous.fragment.text += glyph.text
        previous.fragment.width = widthOf(previous.fragment.text, font.font)
      } else segments.push({ start, end: start + glyph.text.length, view, fragment: { kind: 'text', text: glyph.text, start, textOffset: offset,
        width: widthOf(glyph.text, font.font), height: options.stacked ? font.stackedAscent + font.stackedDescent : font.lineHeight, ...font,
        color: view.color, underline: view.underline, strike: view.strike, hyperlink: view.hyperlink,
        ...(run && typeof run.run.hyperlinkTooltip === 'string' ? { hyperlinkTooltip: run.run.hyperlinkTooltip } : {}) } })
    }
  }
  const firstSegment = (offset: number) => {
    let first = 0, last = segments.length
    while (first < last) { const middle = (first + last) >>> 1; if (segments[middle]!.end <= offset) first = middle + 1; else last = middle }
    return first
  }
  const pieces = (start: number, end: number): SheetBodyFragment[] => {
    const result: SheetBodyFragment[] = []
    for (let index = firstSegment(start); index < segments.length; index++) {
      const segment = segments[index]!
      if (segment.start >= end) break
      if (segment.fragment.kind === 'image') { result.push(segment.fragment); continue }
      const first = Math.max(start, segment.start), last = Math.min(end, segment.end), text = content.stream.slice(first, last)
      if (!text) continue
      result.push({ ...segment.fragment, text, start: first, textOffset: segment.fragment.textOffset + first - segment.start,
        width: widthOf(text, segment.fragment.font) })
    }
    return result
  }
  if (options.stacked) {
    const columns: Array<{ pieces: SheetBodyFragment[]; width: number; height: number }> = []
    let current = { pieces: [] as SheetBodyFragment[], width: 0, height: 0 }
    const flush = () => { columns.push(current); current = { pieces: [], width: 0, height: 0 } }
    for (const segment of segments) {
      const piece = segment.fragment
      if (piece.kind === 'text' && /[\r\n]/u.test(piece.text)) { flush(); continue }
      if (options.wrap && current.pieces.length && current.height + piece.height > options.height) flush()
      current.pieces.push(piece); current.width = Math.max(current.width, piece.width); current.height += piece.height
    }
    if (current.pieces.length || !columns.length) flush()
    const height = columns.reduce((maximum, column) => Math.max(maximum, column.height), 0), fragments: SheetCellBodyLayout['fragments'] = []
    let left = 0
    for (const column of columns) {
      let top = cell.vertical === 'top' ? 0 : cell.vertical === 'bottom' ? height - column.height : (height - column.height) / 2
      for (const piece of column.pieces) {
        fragments.push({ ...piece, left: left + (column.width - piece.width) / 2,
          top: top + (piece.kind === 'text' ? piece.stackedAscent + piece.baselineShift : 0) })
        top += piece.height
      }
      left += column.width
    }
    return { fragments, width: left, height, lineCount: columns.length }
  }
  const horizontal = layoutSheetCellText(content.stream, { width: options.width, lineHeight: base.lineHeight, wrap: options.wrap,
    measure: value => widthOf(value, base.font), measureRange: (_value, start, end) => pieces(start, end).reduce((sum, piece) => sum + piece.width, 0) })
  const fragments: SheetCellBodyLayout['fragments'] = []
  let top = 0
  for (const line of horizontal.lines) {
    const row = pieces(line.start, line.end), metrics = sheetCellTextLineMetrics(row.filter((piece): piece is SheetBodyTextFragment => piece.kind === 'text'), base)
    const height = row.reduce((maximum, piece) => Math.max(maximum, piece.height), Math.max(base.lineHeight, metrics.lineHeight))
    let left = cell.align === 'center' ? (horizontal.width - line.width) / 2 : cell.align === 'right' ? horizontal.width - line.width : 0
    for (const piece of row) {
      fragments.push({ ...piece, left, top: piece.kind === 'image' ? top + height - piece.height
        : top + (height - metrics.lineHeight) / 2 + metrics.ascent + (metrics.originFontSize - piece.originFontSize) * .3 + piece.baselineShift })
      left += piece.width
    }
    top += height
  }
  return { fragments, width: horizontal.width, height: top, lineCount: horizontal.lines.length }
}
