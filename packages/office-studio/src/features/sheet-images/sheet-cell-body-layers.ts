import type { SpreadsheetCell } from '../../domain/model.ts'
import type { SheetHyperlinkSpan } from '../sheet-workbench/sheet-cell-rich-text-hyperlinks.ts'
import { sheetCellImageToPublicBody } from './sheet-image-public.ts'
import { sheetCellRichTextFromPublicBody, synchronizeSheetCellBodyTextStyles } from './sheet-cell-body-style.ts'
import { spliceSheetBodyLabel } from './sheet-image-public-body.ts'

type Entry = Record<string, unknown>
const entry = (value: unknown): Entry => value && typeof value === 'object' && !Array.isArray(value) ? value as Entry : {}

/** The caller has validated the expected label and visible span. Change only
 * the named layer in the text slots. A drawing in that range owns its link. */
export function editLayeredSheetLink(cell: SpreadsheetCell, metadata: Entry, span: SheetHyperlinkSpan, after: string,
  runs: NonNullable<SpreadsheetCell['richText']>, replacement?: { target: string; tooltip?: string }): SpreadsheetCell['richText'] {
  if (!cell.metadata?.publicBody || cell.hyperlink || typeof cell.value !== 'string') return
  const saved = sheetCellImageToPublicBody(cell), body = saved?.body
  if (!body || !Array.isArray(body.customRanges)) return
  const source = body.customRanges.map(entry), links = source.filter(item => item.rangeType === 0)
    .sort((a, b) => Number(a.startIndex) - Number(b.startIndex))
  if (!links.length) return
  const stream = body.dataStream.replace(/\r\n$/, '')
  if (stream.replace(/\u0008/g, '') !== cell.value) return
  const positions: number[] = []
  for (let i = 0; i < stream.length; i++) if (stream[i] !== '\u0008') positions.push(i)
  const start = positions[span.start]!, end = positions[span.end - 1]!
  // Use the visible range at each text offset, even when IDs repeat.
  const selected = new Map<Entry, Array<{ first: number; last: number }>>()
  const stack: Entry[] = []
  let cursor = 0
  for (let i = start; i <= end; i++) {
    if (stream[i] === '\u0008') continue
    while (cursor < links.length && Number(links[cursor]!.startIndex) <= i) stack.push(links[cursor++]!)
    while (stack.length && Number(stack.at(-1)!.endIndex) < i) stack.pop()
    const target = stack.at(-1)
    if (span.linkId !== undefined && target?.rangeId !== span.linkId) throw new Error('选中的超链接已更改。')
    if (!target) continue
    const pieces = selected.get(target) ?? [], prior = pieces.at(-1)
    if (prior && prior.last === i - 1) prior.last = i
    else pieces.push({ first: i, last: i })
    selected.set(target, pieces)
  }
  const ranges: Entry[] = []
  let offset = 0
  const run = replacement ? runs.find(part => (offset += String(part.text).length) > span.start) : undefined
  const named = span.linkId !== undefined || (typeof run?.hyperlinkId === 'string' && selected.size > 0
    && [...selected.keys()].every(item => item.rangeId === run.hyperlinkId))
  // Source order is significant even for disjoint ranges. Only a split can
  // create a new tie, e.g. the suffix of a lower layer starts under a badge.
  const rank = new Map(links.map((link, i) => [link, i]))
  const ties = new Map<number, { slots: number[]; pieces: Array<{ item: Entry; rank: number }> }>()
  const append = (original: Entry, item = original) => {
    if (item.rangeType === 0) {
      const at = Number(item.startIndex)
      let group = ties.get(at)
      if (!group) { group = { slots: [], pieces: [] }; ties.set(at, group) }
      group.slots.push(ranges.length)
      group.pieces.push({ item, rank: rank.get(original)! })
    }
    ranges.push(item)
  }
  for (const item of source) {
    const pieces = selected.get(item)
    if (!pieces) { append(item); continue }
    const properties = { ...entry(item.properties) }
    if (replacement && named) {
      properties.url = replacement.target
      if (replacement.tooltip !== undefined) {
        delete properties._xlsxHyperlinkTooltip
        if (replacement.tooltip) properties.tooltip = replacement.tooltip
        else delete properties.tooltip
      }
    }
    let from = Number(item.startIndex)
    for (const { first, last } of pieces) {
      if (from < first) append(item, { ...item, startIndex: from, endIndex: first - 1 })
      if (replacement && named) append(item, { ...item, startIndex: first, endIndex: last, properties })
      from = last + 1
    }
    if (from <= Number(item.endIndex)) append(item, { ...item, startIndex: from })
  }
  for (const { slots, pieces } of ties.values()) {
    if (slots.length < 2) continue
    pieces.sort((a, b) => a.rank - b.rank)
    slots.forEach((slot, i) => { ranges[slot] = pieces[i]!.item })
  }
  if (replacement && !named) {
    if (!run || typeof run.hyperlinkId !== 'string') throw new Error('选中的超链接已更改。')
    const properties = { url: replacement.target, ...(run.hyperlinkTooltip ? { tooltip: run.hyperlinkTooltip } : {}) }
    // Split at underlying boundaries so the replacement stays above them.
    const cuts = new Set(links.map(link => Number(link.startIndex)))
    for (let i = start; i <= end;) {
      if (stream[i] === '\u0008') { i++; continue }
      const left = i++
      while (i <= end && stream[i] !== '\u0008' && !cuts.has(i)) i++
      ranges.push({ rangeType: 0, rangeId: run.hyperlinkId, startIndex: left, endIndex: i - 1, properties })
    }
  }
  body.customRanges = ranges
  if (cell.value !== after) spliceSheetBodyLabel(body, cell.value, span.start, span.end,
    after.slice(span.start, after.length - (cell.value.length - span.end)))
  // Rebuild fonts on a detached view so a removed top layer can reveal its
  // original lower target before canonical text runs are projected again.
  const styled: { body: Entry } = { body: { ...body, customRanges: [] as Entry[] } }
  synchronizeSheetCellBodyTextStyles(styled, runs)
  body.textRuns = styled.body.textRuns
  const projected = sheetCellRichTextFromPublicBody(saved)
  if (!projected) return
  metadata.publicBody = saved
  return mergeProjectedLinks(runs, projected)
}

/** Match only the visible link fields so native runs and empty markers survive. */
function mergeProjectedLinks(runs: readonly Entry[], projected: readonly Entry[]): Entry[] {
  const result: Entry[] = []
  let index = 0, consumed = 0
  for (const run of runs) {
    const text = String(run.text)
    if (!text) { result.push(run); continue }
    for (let start = 0; start < text.length;) {
      const visible = projected[index]
      if (!visible || typeof visible.text !== 'string' || visible.text.length <= consumed) throw new Error('单元格正文与当前文字不一致。')
      const length = Math.min(visible.text.length - consumed, text.length - start)
      const piece: Entry = { ...run, text: text.slice(start, start + length) }
      if (start) delete piece.id
      for (const key of ['hyperlink', 'hyperlinkId', 'hyperlinkTooltip']) {
        if (visible[key] === undefined) delete piece[key]
        else piece[key] = visible[key]
      }
      const metadata = { ...entry(run.metadata) }
      delete metadata.sheetCellBodyHyperlinkRange
      Object.assign(metadata, entry(visible.metadata))
      piece.metadata = metadata
      result.push(piece)
      start += length
      consumed += length
      if (consumed === visible.text.length) { index++; consumed = 0 }
    }
  }
  return result
}
