import { sheetCellRichTextMatches, spliceSheetCellRichText } from './sheet-cell-rich-text-edit.ts'
import { sheetTextGraphemes } from './sheet-cell-text-layout.ts'

export interface SheetHyperlinkSpan { start: number; end: number; expectedText?: string; linkId?: string }
interface HyperlinkDetails { target: string; tooltip?: string; id?: string }
export interface SheetRichTextHyperlink extends SheetHyperlinkSpan, HyperlinkDetails { display: string }

export function sheetRichTextHyperlinks(runs: ReadonlyArray<Record<string, unknown>> | undefined | null,
  text: string): SheetRichTextHyperlink[] {
  if (!runs?.length || !sheetCellRichTextMatches(runs, text)) return []
  const links: SheetRichTextHyperlink[] = []
  let offset = 0
  for (const run of runs) {
    const display = run.text as string, start = offset
    offset += display.length
    if (!display || typeof run.hyperlink !== 'string' || !run.hyperlink) continue
    const id = typeof run.hyperlinkId === 'string' ? run.hyperlinkId : undefined
    const tooltip = typeof run.hyperlinkTooltip === 'string' ? run.hyperlinkTooltip : undefined
    const previous = links.at(-1)
    if (previous && previous.end === start && previous.target === run.hyperlink && previous.id === id && previous.tooltip === tooltip) {
      previous.end = offset
      previous.display += display
    } else links.push({ start, end: offset, display, target: run.hyperlink, id, tooltip })
  }
  return links
}

export function withoutSheetRichTextHyperlink(run: Record<string, unknown>): Record<string, unknown> {
  const { hyperlink: _link, hyperlinkId: _id, hyperlinkTooltip: _tip, ...plain } = run
  const metadata = plain.metadata
  if (metadata && typeof metadata === 'object' && Object.hasOwn(metadata, 'sheetCellBodyHyperlinkRange')) {
    const { sheetCellBodyHyperlinkRange: _range, ...rest } = metadata as Record<string, unknown>
    if (Object.keys(rest).length) plain.metadata = rest
    else delete plain.metadata
  }
  return plain
}

export function editSheetRichTextHyperlink(text: string, runs: ReadonlyArray<Record<string, unknown>> | undefined,
  span: SheetHyperlinkSpan, display: string | undefined, details?: HyperlinkDetails, inherited?: HyperlinkDetails): {
    value: string; runs: ReadonlyArray<Record<string, unknown>>
  } {
  const { start, end } = span
  const boundaries = new Set(sheetTextGraphemes(text).map(grapheme => grapheme.offset))
  if (span.expectedText !== undefined && span.expectedText !== text || start >= end || !boundaries.has(start)
    || end !== text.length && !boundaries.has(end)) throw new Error('超链接文字选区已变更或无效。')
  if (runs?.length && !sheetCellRichTextMatches(runs, text)) throw new Error('单元格富文本与当前文字不一致。')
  const source = (runs?.length ? runs : [{ text }]).map(run => inherited && typeof run.hyperlink !== 'string'
    ? { ...run, hyperlink: inherited.target, hyperlinkTooltip: inherited.tooltip } : run)
  const matching = sheetRichTextHyperlinks(source, text).find(link => link.start === start && link.end === end)
  if (span.linkId !== undefined && matching?.id !== span.linkId) throw new Error('选中的超链接已更改。')
  const label = display || text.slice(start, end), stop = start + label.length
  const value = text.slice(0, start) + label + text.slice(end)
  const sourceRuns = label === text.slice(start, end) ? source : spliceSheetCellRichText(source, text,
    { start, end, text: label, deletedText: text.slice(start, end), origin: 'programmatic' })
  if (!sourceRuns) throw new Error('超链接显示文字无法应用到当前单元格。')
  const id = details ? details.id ?? matching?.id ?? crypto.randomUUID() : undefined
  const tooltip = details?.tooltip === undefined ? matching?.tooltip : details.tooltip.trim()
  const result: Record<string, unknown>[] = []
  let offset = 0
  for (const run of sourceRuns) {
    const content = run.text as string, first = offset
    offset += content.length
    if (!content || offset <= start || first >= stop) { result.push(run); continue }
    const from = Math.max(start - first, 0), to = Math.min(stop - first, content.length)
    const selected: Record<string, unknown> = { ...withoutSheetRichTextHyperlink(run), text: content.slice(from, to) }
    if (id !== undefined && run.hyperlinkId === id && run.metadata !== undefined) selected.metadata = run.metadata
    if (from > 0) {
      result.push({ ...run, text: content.slice(0, from) })
      delete selected.id
    }
    result.push(details ? { ...selected, hyperlink: details.target, hyperlinkId: id,
      ...(tooltip ? { hyperlinkTooltip: tooltip } : {}) } : selected)
    if (to < content.length) {
      const suffix: Record<string, unknown> = { ...run, text: content.slice(to) }
      delete suffix.id
      result.push(suffix)
    }
  }
  return { value, runs: result }
}
