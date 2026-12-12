import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutMeasurer, LayoutRect, LayoutRightTabStop, LayoutTabLeader } from '../layout/document-layout-types'
import { blockAtPoint, runText, sliceRuns, type DocumentSelection } from '../model/document-model'
import { wrapRuns } from '../layout/document-text-layout'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentTextFields } from '../model/document-text-fields'
import { documentTocBlocks, documentTocIdForSelection, documentTocOptionsAtBlock } from './document-toc'
import { documentTocPageResultField } from './document-toc-instructions'

function record(value: unknown): Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}

function nativeLeader(value: unknown): LayoutTabLeader | undefined {
  return value === undefined || value === 'none' ? 'none' : value === 'dot' ? 'dots' : value === 'hyphen' ? 'dashes'
    : value === 'underscore' ? 'underline' : value === 'heavy' ? 'heavy' : value === 'middleDot' ? 'middleDots' : undefined
}

/** Fixed paragraph-style inheritance replaces stops by position before clear
 * declarations hide inherited stops. Marker and page destinations share it. */
function effectiveNativeTocTabStops(values: readonly unknown[]) {
  const stops = new Map<number, Record<string, unknown>>()
  for (const value of values) {
    const stop = record(value)
    if (typeof stop.positionTwips !== 'number' || !Number.isSafeInteger(stop.positionTwips) || stop.positionTwips < 0) continue
    stops.set(stop.positionTwips, stop)
  }
  return [...stops].flatMap(([positionTwips, stop]) => stop.clear === true || stop.alignment === 'clear'
    ? [] : [{ positionTwips, alignment: stop.alignment, leader: stop.leader }])
    .sort((a, b) => a.positionTwips - b.positionTwips)
}

export interface DocumentTocPageTab {
  /** UTF-16 position of the actual tab immediately before a PAGEREF result. */
  offset: number
  stops: readonly Omit<LayoutRightTabStop, 'offset'>[]
}

/** Native w:pos is twips; 1 CSS px = 15 twips at 96 dpi. Nothing is written to the model. */
export function documentTocPageTab(block: DocumentBlock): DocumentTocPageTab | undefined {
  const metadata = record(block.metadata.documentToc), options = documentTocOptionsAtBlock(block)
  if (metadata.role !== 'entry' || !options) return undefined
  const text = runText(block.runs)
  const page = documentTextFields(block).find(field => documentTocPageResultField(field) && (!field.endBlockId || field.endBlockId === block.id)
    && field.startOffset > 0 && text[field.startOffset - 1] === '\t')
  if (!page) return undefined
  const source = record(block.metadata.source), details = record(source.details), style = record(details.style)
  const sourceStops = Array.isArray(style.tabStops) ? style.tabStops : []
  const nativeStops = effectiveNativeTocTabStops(sourceStops).flatMap(stop => {
    const leader = nativeLeader(stop.leader)
    if (stop.alignment !== 'right' || leader === undefined) return []
    return [{ right: stop.positionTwips / 15, leader }]
  })
  // The retained result and its actual paragraph stops can differ from the TOC
  // instruction. Use a supported source stop even when the instruction says \p.
  if (nativeStops.length) return { offset: page.startOffset - 1, stops: nativeStops }
  // An unsupported explicit stop must not silently become a generated dot leader.
  if (sourceStops.length || !options.rightAlignPageNumbers) return undefined
  return { offset: page.startOffset - 1, stops: [{ leader: options.tabLeader }] }
}

export interface DocumentTocEntryTabContext {
  titleTabOffsets?: readonly number[]
  noTabHangIndent?: boolean
}

/** Fixed v1.6.3 formatEntryTab: measure the actual marker runs and position its
 * left stop independently from the following right-aligned PAGEREF stop. */
export function documentTocEntryTab(block: DocumentBlock, measurer: LayoutMeasurer, available: number,
  context: DocumentTocEntryTabContext = {}): LayoutRightTabStop | undefined {
  const metadata = record(block.metadata.documentToc), text = runText(block.runs), numbered = typeof metadata.numberingText === 'string' && !!metadata.numberingText
  const firstTab = text.indexOf('\t'), pageTab = documentTocPageTab(block)
  const prefix = numbered ? metadata.numberingText as string : metadata.native && firstTab > 0 && firstTab !== pageTab?.offset ? text.slice(0, firstTab) : undefined
  if (metadata.role !== 'entry' || !prefix || !text.startsWith(prefix + '\t')) return undefined
  const width = wrapRuns(sliceRuns(block.runs, 0, prefix.length), Number.MAX_SAFE_INTEGER, measurer, false, undefined, undefined, undefined,
    { softWrap: false })[0]?.width ?? 0
  if (!Number.isFinite(width) || !Number.isFinite(available) || available <= 0) return undefined
  const first = block.style.indentFirstLine ?? 0, start = block.style.indentStart ?? block.style.indent * 24
  const hanging = first > 0 ? 0 : block.style.hanging ?? 0, numberEnd = start + Math.max(first, 0) - hanging + width
  const style = record(record(record(block.metadata.source).details).style)
  const resetNumberedEntry = numbered && record(metadata.numberingTabContext).resetEntryParagraphFormatting === true
    && record(metadata.numberingTabContext).resolvedParagraphFormatting !== true
  const stops = effectiveNativeTocTabStops(Array.isArray(style.tabStops) ? style.tabStops : []).flatMap(stop => {
    return resetNumberedEntry && stop.alignment !== 'right'
      ? [] : [{ position: stop.positionTwips / 15, alignment: stop.alignment }]
  })
  const next = stops.find(stop => stop.position > numberEnd)
  if (next && (next.alignment === 'left' || next.alignment === undefined) && next.position < available)
    return { offset: prefix.length, right: next.position, leader: 'none', alignment: 'left' }
  const resetEntry = record(metadata.numberingTabContext).resetEntryParagraphFormatting === true
  if (!numbered && !resetEntry) return undefined
  const limit = Math.min(next?.position ?? Infinity, available)
  const noTabHangIndent = context.noTabHangIndent ?? record(metadata.numberingTabContext).noTabHangIndent === true
  const hangingStop = hanging > 0 && !noTabHangIndent && start > numberEnd && start < limit
  const interval = 11 * 4 / 3
  const styleStop = (resetEntry ? context.titleTabOffsets : undefined)?.filter(offset => Number.isFinite(offset) && offset > 0).sort((a, b) => a - b)
    .find(offset => offset >= numberEnd + interval - 1e-6 && offset < limit)
  const position = hangingStop ? start : styleStop ?? (Math.floor(numberEnd / interval + 1e-6) + 2) * interval
  return { offset: prefix.length, right: position, leader: 'none', alignment: 'left' }
}

export interface DocumentTocHighlightRect extends LayoutRect { page: number }
export interface DocumentTocHighlightLayout { tocId: string; ranges: DocumentTocHighlightRect[]; outlines: DocumentTocHighlightRect[] }

/** Read-only context fill and four-pixel outlines per physical page/flow fragment. */
export function documentTocHighlightLayout(model: DocumentModel, layout: DocumentLayout, selection: DocumentSelection): DocumentTocHighlightLayout | undefined {
  const tocId = documentTocIdForSelection(model, selection)
  if (!tocId) return undefined
  for (const point of [selection.anchor, selection.focus]) {
    const block = blockAtPoint(model, point)
    if (!block || !isDocumentTextBoundary(runText(block.runs), point.offset)) return undefined
  }
  const ids = new Set(documentTocBlocks(model, tocId).map(block => block.id))
  const ranges: DocumentTocHighlightRect[] = [], bounds = new Map<string, DocumentTocHighlightRect>()
  for (const line of layout.lines) {
    const page = layout.pages[line.page]
    if (!ids.has(line.target.cellBlockId ?? line.target.blockId) || !page || page.isParityBlank) continue
    const range = { page: line.page, x: line.x, y: line.y, width: Math.max(2, line.width), height: line.height }
    ranges.push(range)
    const key = `${line.page}:${line.sectionFragment ?? ''}:${line.column ?? 0}:${line.target.cellBlockId ? `${line.target.blockId}:${line.target.row}:${line.target.col}` : ''}`, previous = bounds.get(key)
    if (!previous) { bounds.set(key, { ...range }); continue }
    const left = Math.min(previous.x, range.x), top = Math.min(previous.y, range.y)
    const right = Math.max(previous.x + previous.width, range.x + range.width), bottom = Math.max(previous.y + previous.height, range.y + range.height)
    bounds.set(key, { page: line.page, x: left, y: top, width: right - left, height: bottom - top })
  }
  if (!ranges.length) return undefined
  return { tocId, ranges, outlines: [...bounds.values()].map(bound => ({ ...bound, x: bound.x - 4, y: bound.y - 4,
    width: bound.width + 8, height: bound.height + 8 })) }
}
