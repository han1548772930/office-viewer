import type { FontStyle } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { normalizeSheetStyleInput } from '../sheet-workbench/sheet-style-inheritance.ts'
import { SHEET_FONT_STYLE_FIELDS } from '../sheet-workbench/sheet-style-inheritance.ts'
import { sheetStyleToPublicData } from '../sheet-workbench/sheet-public-style.ts'
import { sheetCellRichTextFontValue } from '../sheet-workbench/sheet-cell-rich-text-style.ts'

const object = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
const textOf = (body: Record<string, unknown>) => typeof body.dataStream === 'string' ? body.dataStream.replace(/\r\n$/, '') : ''
interface Span { start: number; end: number; source: Record<string, unknown>; link: boolean }

export function sheetBodyLinkTooltip(properties: Record<string, unknown>): string | undefined {
  const tip = properties.tooltip ?? properties._xlsxHyperlinkTooltip
  return typeof tip === 'string' ? tip : undefined
}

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
      if (span.link) {
        // The drawing hit-test and native click writer resolve overlaps by
        // latest start, then by source order for equal starts.
        if (!linkSource || span.start >= Number(linkSource.startIndex)) linkSource = span.source
      }
      else { style = { ...style, ...object(span.source.ts) }; runSource = span.source }
    }
    const normalized = normalizeSheetStyleInput(style)
    if (!normalized || typeof normalized === 'string') throw new TypeError('单元格正文文字样式无效。')
    const link = object(linkSource?.properties)
    runs.push({ text, ...(normalized.font ? { font: cloneModel(normalized.font) } : {}),
      ...(linkSource ? { hyperlink: link.url,
        ...(typeof linkSource.rangeId === 'string' ? { hyperlinkId: linkSource.rangeId } : {}),
        ...(sheetBodyLinkTooltip(link) !== undefined ? { hyperlinkTooltip: sheetBodyLinkTooltip(link) } : {}) } : {}), metadata: {
        ...(runSource ? { sheetCellBodyTextRun: cloneModel(runSource) } : {}),
        ...(linkSource ? { sheetCellBodyHyperlinkRange: cloneModel(linkSource) } : {}) } })
  }
  return runs
}

/** Image slots have no canonical text offset. Keep their own links when a
 * font edit rebuilds the public text ranges. Never widen a text link over a slot. */
export function sheetBodyPictureLinks(body: Record<string, unknown>): Map<number, Record<string, unknown>> {
  const result = new Map<number, Record<string, unknown>>(), stream = textOf(body)
  if (!Array.isArray(body.customRanges) || !stream.includes('\u0008')) return result
  const links = body.customRanges.map(object).filter(item => item.rangeType === 0 && typeof object(item.properties).url === 'string'
    && Number.isSafeInteger(item.startIndex) && Number.isSafeInteger(item.endIndex) && Number(item.startIndex) >= 0 && Number(item.endIndex) >= Number(item.startIndex))
    .sort((a, b) => Number(a.startIndex) - Number(b.startIndex))
  let cursor = 0
  const active: Record<string, unknown>[] = []
  for (let i = stream.indexOf('\u0008'); i !== -1; i = stream.indexOf('\u0008', i + 1)) {
    while (cursor < links.length && Number(links[cursor]!.startIndex) <= i) active.push(links[cursor++]!)
    while (active.length && Number(active.at(-1)!.endIndex) < i) active.pop()
    if (active.length) result.set(i, active.at(-1)!)
  }
  return result
}

export function clearSheetBodyLinks(metadata: Record<string, unknown>): boolean {
  const saved = object(metadata.publicBody), body = object(saved.body)
  if (!Array.isArray(body.customRanges)) return false
  const customRanges = body.customRanges.filter(item => object(item).rangeType !== 0)
  if (customRanges.length === body.customRanges.length) return false
  metadata.publicBody = { ...saved, body: { ...body, customRanges } }
  return true
}

function sameLinkFields(left: Record<string, unknown>, right: Record<string, unknown>): boolean {
  // Do not discard vendor data or native tooltip aliases when rejoining
  // slices of one link after an unrelated font operation.
  const fields = (link: Record<string, unknown>) => Object.keys(link)
    .filter(key => key !== 'startIndex' && key !== 'endIndex')
  const keys = fields(left)
  return keys.length === fields(right).length && keys.every(key => Object.hasOwn(right, key)
    && (left[key] === right[key] || JSON.stringify(left[key]) === JSON.stringify(right[key])))
}

// Only the winning hyperlink is represented by a text run. Keep the complete
// author list if the visible targets still match, including equal-start ties.
function keepOriginalLinks(body: Record<string, unknown>, stream: string, links: Record<string, unknown>[]): boolean {
  if (!Array.isArray(body.customRanges)) return false
  const source = body.customRanges.map(object).filter(item => item.rangeType === 0)
    .sort((a, b) => Number(a.startIndex) - Number(b.startIndex))
  if (!source.length) return false
  const active: Record<string, unknown>[] = []
  let index = 0, run = 0
  for (let offset = 0; offset < stream.length; offset++) {
    if (stream[offset] === '\u0008') continue
    while (index < source.length && Number(source[index]!.startIndex) <= offset) active.push(source[index++]!)
    while (active.length && Number(active.at(-1)!.endIndex) < offset) active.pop()
    while (run < links.length && Number(links[run]!.endIndex) < offset) run++
    const left = active.at(-1), right = run < links.length && Number(links[run]!.startIndex) <= offset ? links[run] : undefined
    if (!left || !right) { if (left !== right) return false; continue }
    if (typeof left.rangeId === 'string' && left.rangeId !== right.rangeId) return false
    const a = object(left.properties), b = object(right.properties)
    if (a.url !== b.url || sheetBodyLinkTooltip(a) !== sheetBodyLinkTooltip(b)) return false
  }
  return true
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
  // Preserve the original formatting layers of drawing slots and the final
  // paragraph mark. Neither is represented in canonical text offsets.
  const slots: number[] = []
  for (let i = 0; i < stream.length; i++) if (stream[i] === '\u0008') slots.push(i)
  const length = typeof body.dataStream === 'string' ? body.dataStream.length : stream.length
  for (const raw of Array.isArray(body.textRuns) ? body.textRuns : []) {
    const original = object(raw), start = Number(original.st), end = Number(original.ed)
    if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end <= start || end > length) continue
    let lo = 0, hi = slots.length
    while (lo < hi) {
      const mid = (lo + hi) >>> 1
      if (slots[mid]! < start) lo = mid + 1
      else hi = mid
    }
    for (let k = lo; k < slots.length && slots[k]! < end; k++) {
      const st = slots[k]!
      textRuns.push({ ...cloneModel(original), st, ed: st + 1 })
    }
    if (end > stream.length) textRuns.push({ ...cloneModel(original), st: Math.max(stream.length, start), ed: end })
  }
  let offset = 0
  for (const run of richText) {
    const start = offset; offset += (run.text as string).length
    if (offset === start) continue
    const metadata = object(run.metadata), source = object(metadata.sheetCellBodyTextRun), font: Partial<FontStyle> = {}
    for (const field of SHEET_FONT_STYLE_FIELDS) {
      const current = sheetCellRichTextFontValue(run, field)
      if (current !== undefined && current !== null) Object.assign(font, { [field]: current })
    }
    const ts = sheetStyleToPublicData({ font, metadata: { sourceStyle: object(source.ts) } })
    let segment = start
    for (let end = start + 1; end <= offset; end++) {
      if (end < offset && at(end) === at(end - 1) + 1) continue
      textRuns.push({ ...cloneModel(source), st: at(segment), ed: at(end - 1) + 1, ts: cloneModel(ts) })
      segment = end
    }
    if (typeof run.hyperlink === 'string' && run.hyperlink) {
      const saved = object(metadata.sheetCellBodyHyperlinkRange)
      const rangeId = typeof run.hyperlinkId === 'string' ? run.hyperlinkId
        : typeof saved.rangeId === 'string' ? saved.rangeId : `cell-link-${start}-${offset}`
      const properties: Record<string, unknown> = { ...cloneModel(object(saved.properties)), url: run.hyperlink }
      if (typeof run.hyperlinkTooltip === 'string') {
        if (properties.tooltip !== undefined || properties._xlsxHyperlinkTooltip !== run.hyperlinkTooltip) properties.tooltip = run.hyperlinkTooltip
      } else delete properties.tooltip
      if (properties._xlsxHyperlinkTooltip !== run.hyperlinkTooltip) delete properties._xlsxHyperlinkTooltip
      let first = start
      for (let end = start + 1; end <= offset; end++) {
        if (end < offset && at(end) === at(end - 1) + 1) continue
        links.push({ ...cloneModel(saved), startIndex: at(first), endIndex: at(end - 1), rangeId, rangeType: 0, properties })
        first = end
      }
    }
  }
  body.textRuns = textRuns.sort((left, right) => Number(left.st) - Number(right.st))
  if (keepOriginalLinks(body, stream, links)) { value.body = body; return }
  const otherRanges = (Array.isArray(body.customRanges) ? body.customRanges : []).filter(raw => object(raw).rangeType !== 0)
  for (const [index, range] of sheetBodyPictureLinks(body)) links.push({ ...range, startIndex: index, endIndex: index })
  const joined: Record<string, unknown>[] = []
  for (const link of links.sort((left, right) => Number(left.startIndex) - Number(right.startIndex))) {
    const previous = joined.at(-1)
    if (previous && link.rangeId && previous.rangeId === link.rangeId && previous.endIndex === Number(link.startIndex) - 1
      && sameLinkFields(previous, link)) previous.endIndex = link.endIndex
    else joined.push(link)
  }
  if (joined.length || otherRanges.length) body.customRanges = [...otherRanges, ...joined]
  else delete body.customRanges
  value.body = body
}
