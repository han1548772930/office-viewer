import type { FontStyle } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetStyleInput } from '../sheet-workbench/sheet-style-inheritance.ts'
import { SHEET_FONT_STYLE_FIELDS } from '../sheet-workbench/sheet-style-inheritance.ts'
import { sheetStyleToPublicData } from '../sheet-workbench/sheet-public-style.ts'
import { sheetCellRichTextFontValue } from '../sheet-workbench/sheet-cell-rich-text-style.ts'

const object = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const textOf = (body: Record<string, unknown>) => typeof body.dataStream === 'string' ? body.dataStream.replace(/\r\n$/, '') : ''
interface Span { start: number; end: number; source: Record<string, unknown>; link: boolean }

/** Public offsets include drawing sentinels; canonical rich-text offsets include only real text. */
export function sheetCellRichTextFromPublicBody(value: unknown): Record<string, unknown>[] | undefined {
  const body = object(object(value).body), stream = textOf(body)
  if (body.textRuns === undefined && body.customRanges === undefined) return undefined
  if (body.textRuns !== undefined && !Array.isArray(body.textRuns) || body.customRanges !== undefined && !Array.isArray(body.customRanges)) throw new TypeError('单元格正文的文字运行和链接范围必须是数组。')
  const spans: Span[] = [], cuts = new Set([0, stream.length])
  const add = (source: Record<string, unknown>, start: unknown, end: unknown, link: boolean) => {
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || Number(start) < 0 || Number(end) < Number(start)
      || Number(end) > (typeof body.dataStream === 'string' ? body.dataStream.length : 0)) throw new RangeError('单元格正文文字运行的 UTF-16 范围无效。')
    const first = Math.min(Number(start), stream.length), last = Math.min(Number(end), stream.length)
    if (first < last) { spans.push({ start: first, end: last, source, link }); cuts.add(first); cuts.add(last) }
  }
  for (const raw of Array.isArray(body.textRuns) ? body.textRuns : []) {
    const run = object(raw)
    if (raw !== run) throw new TypeError('单元格正文文字运行必须是对象。')
    add(run, run.st, run.ed, false)
  }
  for (const raw of Array.isArray(body.customRanges) ? body.customRanges : []) {
    const range = object(raw)
    if (range.rangeType !== 0) continue
    if (typeof object(range.properties).url !== 'string') throw new TypeError('单元格正文链接没有有效 URL。')
    add(range, range.startIndex, Number(range.endIndex) + 1, true)
  }
  for (let index = 0; index < stream.length; index++) if (stream[index] === '\u0008') { cuts.add(index); cuts.add(index + 1) }
  const events = new Map<number, { starts: number[]; ends: number[] }>()
  const eventAt = (at: number) => { let event = events.get(at); if (!event) { event = { starts: [], ends: [] }; events.set(at, event) } return event }
  spans.forEach((span, index) => { eventAt(span.start).starts.push(index); eventAt(span.end).ends.push(index) })
  const boundaries = [...cuts].sort((left, right) => left - right), active = new Set<number>(), runs: Record<string, unknown>[] = []
  for (let index = 0; index + 1 < boundaries.length; index++) {
    const from = boundaries[index]!, to = boundaries[index + 1]!, event = events.get(from)
    for (const ended of event?.ends ?? []) active.delete(ended)
    for (const started of event?.starts ?? []) active.add(started)
    const text = stream.slice(from, to).replace(/\u0008/g, '')
    if (!text) continue
    let style: Record<string, unknown> = {}, runSource: Record<string, unknown> | undefined, linkSource: Record<string, unknown> | undefined
    for (const at of [...active].sort((left, right) => left - right)) {
      const span = spans[at]!
      if (span.link) linkSource = span.source
      else { style = { ...style, ...object(span.source.ts) }; runSource = span.source }
    }
    const normalized = normalizeSheetStyleInput(style)
    if (!normalized || typeof normalized === 'string') throw new TypeError('单元格正文文字样式无效。')
    const link = object(linkSource?.properties)
    runs.push({ text, ...(normalized.font ? { font: cloneModel(normalized.font) } : {}),
      ...(linkSource ? { hyperlink: link.url,
        ...(typeof linkSource.rangeId === 'string' ? { hyperlinkId: linkSource.rangeId } : {}),
        ...(typeof link.tooltip === 'string' ? { hyperlinkTooltip: link.tooltip } : {}) } : {}), metadata: {
        ...(runSource ? { sheetCellBodyTextRun: cloneModel(runSource) } : {}),
        ...(linkSource ? { sheetCellBodyHyperlinkRange: cloneModel(linkSource) } : {}) } })
  }
  return runs
}

/** Current canonical runs replace known public font fields while retaining unknown source attributes. */
export function synchronizeSheetCellBodyTextStyles(value: Record<string, unknown>, richText: ReadonlyArray<Record<string, unknown>> | null | undefined): void {
  if (!richText?.length) return
  const body = object(value.body), stream = textOf(body), text = stream.replace(/\u0008/g, '')
  if (!richText.every(run => typeof run.text === 'string') || richText.map(run => run.text).join('') !== text) return
  const positions: number[] = []
  for (let index = 0; index < stream.length; index++) if (stream[index] !== '\u0008') positions.push(index)
  const at = (offset: number) => offset < positions.length ? positions[offset]! : stream.length
  const textRuns: Record<string, unknown>[] = [], links: Record<string, unknown>[] = []
  let offset = 0
  for (const run of richText) {
    const start = offset; offset += (run.text as string).length
    if (offset === start) continue
    const metadata = object(run.metadata), source = object(metadata.sheetCellBodyTextRun), font: Partial<FontStyle> = {}
    for (const field of SHEET_FONT_STYLE_FIELDS) {
      const current = sheetCellRichTextFontValue(run, field)
      if (current !== undefined && current !== null) Object.assign(font, { [field]: current })
    }
    textRuns.push({ ...cloneModel(source), st: at(start), ed: at(offset - 1) + 1,
      ts: sheetStyleToPublicData({ font, metadata: { sourceStyle: object(source.ts) } }) })
    if (typeof run.hyperlink === 'string' && run.hyperlink) {
      const saved = object(metadata.sheetCellBodyHyperlinkRange)
      const rangeId = typeof run.hyperlinkId === 'string' ? run.hyperlinkId
        : typeof saved.rangeId === 'string' ? saved.rangeId : `cell-link-${start}-${offset}`
      const properties: Record<string, unknown> = { ...cloneModel(object(saved.properties)), url: run.hyperlink }
      if (typeof run.hyperlinkTooltip === 'string') properties.tooltip = run.hyperlinkTooltip
      else if (typeof properties.tooltip === 'string') delete properties.tooltip
      const previous = links.at(-1), prior = object(previous?.properties)
      if (previous && previous.rangeId === rangeId && previous.endIndex === at(start) - 1
        && prior.url === properties.url && prior.tooltip === properties.tooltip) previous.endIndex = at(offset - 1)
      else links.push({ ...cloneModel(saved), startIndex: at(start), endIndex: at(offset - 1), rangeId, rangeType: 0, properties })
    }
  }
  body.textRuns = textRuns
  const otherRanges = (Array.isArray(body.customRanges) ? body.customRanges : []).filter(raw => object(raw).rangeType !== 0)
  if (links.length || otherRanges.length) body.customRanges = [...otherRanges, ...links]
  else delete body.customRanges
  value.body = body
}
