import type { SpreadsheetCell } from '../../domain/model.ts'
import { spliceSheetBodyLabel } from './sheet-image-public-body.ts'
import { sheetCellBodyContent } from './sheet-cell-body-content.ts'
import { sheetCellImageToPublicBody } from './sheet-image-public.ts'
import { sheetBodyPictureLinks, synchronizeSheetCellBodyTextStyles } from './sheet-cell-body-style.ts'
import { sheetCellRichTextMatches } from '../sheet-workbench/sheet-cell-rich-text-edit.ts'

/** null selects an unlinked drawing. A duplicate URL alone cannot identify a picture. */
export interface SheetPictureLinkSelection {
  pictureId: string
  expectedTarget: string | null
  linkId?: string
}

type Entry = Record<string, unknown>
const record = (value: unknown): Entry => value && typeof value === 'object' && !Array.isArray(value) ? value as Entry : {}

// Legacy snapshots keep the plain caption outside the drawing. Materialize it
// before adding a sentinel so future text offsets still address the caption.
function editableBody(cell: SpreadsheetCell) {
  return sheetCellImageToPublicBody(!cell.metadata?.publicBody && cell.image && !cell.richText?.length
    && typeof cell.value === 'string' && cell.value ? { ...cell, richText: [{ text: cell.value }] } : cell)
}

/** Split the inclusive public range around just one drawing. All mutations are on a detached body. */
export function editSheetPictureLink(cell: SpreadsheetCell, selection: SheetPictureLinkSelection,
  replacement?: { target: string; tooltip?: string }): SpreadsheetCell {
  const value = editableBody(cell)
  if (!value?.body || cell.formula) throw new Error('选中的图片已更改。')
  // Body projections are cached by envelope identity. Keep this pre-edit read
  // out of the cache entry for the detached body published below.
  const metadata = { ...cell.metadata, publicBody: { ...value } }
  const content = sheetCellBodyContent({ image: cell.image, metadata })
  const picture = content?.atoms.find(atom => atom.kind === 'image' && atom.image.id === selection.pictureId)
  const body = record(value.body), at = picture?.start
  if (!content || picture?.kind !== 'image' || at === undefined || typeof body.dataStream !== 'string'
    || body.dataStream[at] !== '\u0008' || record(picture.image.metadata?.publicDrawing).visible === false
    || !Array.isArray(body.customBlocks) || body.customBlocks.filter(block => record(block).blockId === selection.pictureId).length !== 1
    || !body.customBlocks.some(block => record(block).blockId === selection.pictureId && record(block).startIndex === at)) {
    throw new Error('选中的图片已更改。')
  }
  const inherited = cell.hyperlink, oldTarget = picture.link?.hyperlink ?? inherited ?? null
  if (oldTarget !== selection.expectedTarget || picture.link?.hyperlinkId !== selection.linkId || !replacement && !oldTarget) {
    throw new Error('选中的图片超链接已更改。')
  }
  const priorTip = typeof cell.metadata?.hyperlinkTooltip === 'string' ? cell.metadata.hyperlinkTooltip : undefined
  const slots = sheetBodyPictureLinks(body), source = slots.get(at)
  const ranges: Entry[] = []
  let suffix: Entry | undefined
  for (const raw of Array.isArray(body.customRanges) ? body.customRanges : []) {
    const item = record(raw), start = Number(item.startIndex), end = Number(item.endIndex)
    // Shared URLs and even duplicated range IDs are legal in imported bodies.
    // Remove only the visible range at this slot, revealing the one below it.
    if (item !== source) { ranges.push(item); continue }
    if (start < at) ranges.push({ ...item, endIndex: at - 1 })
    if (end > at) suffix = { ...item, startIndex: at + 1 }
  }
  // A suffix used to begin before every link starting on the next slot.
  // Preserve that precedence and leave unrelated extensions in source order.
  if (suffix) {
    const tie = ranges.findIndex(item => item.rangeType === 0 && item.startIndex === at + 1)
    ranges.splice(tie < 0 ? ranges.length : tie, 0, suffix)
  }
  let richText = cell.richText
  if (inherited) {
    const text = content.text
    if (text !== String(cell.value ?? '') || richText?.length && !sheetCellRichTextMatches(richText, text)) {
      throw new Error('单元格正文与当前文字不一致。')
    }
    const inheritedId = crypto.randomUUID()
    if (text) {
      const runs: ReadonlyArray<Entry> = richText?.length ? richText : [{ text }]
      richText = runs.map(run => run.hyperlink ? run : { ...run, hyperlink: inherited, hyperlinkId: inheritedId,
        ...(priorTip ? { hyperlinkTooltip: priorTip } : {}) })
    }
    for (const atom of content.atoms) if (atom.kind === 'image' && atom.start !== at && !slots.has(atom.start)) {
      if (body.dataStream[atom.start] !== '\u0008') throw new Error('单元格正文缺少图片位置。')
      ranges.push({ rangeType: 0, rangeId: inheritedId, startIndex: atom.start, endIndex: atom.start,
        properties: { url: inherited, ...(priorTip ? { tooltip: priorTip } : {}) } })
    }
  }
  if (replacement) {
    const properties: Entry = { ...record(source?.properties), url: replacement.target }
    const tip = replacement.tooltip ?? (source ? picture.link?.hyperlinkTooltip : priorTip)
    if (tip) properties.tooltip = tip
    else delete properties.tooltip
    if (properties._xlsxHyperlinkTooltip !== tip) delete properties._xlsxHyperlinkTooltip
    const isolated = source && source.startIndex === at && source.endIndex === at
      && !ranges.some(range => range.rangeType === 0 && range.rangeId === source.rangeId)
    ranges.push({ ...source, rangeType: 0, startIndex: at, endIndex: at, properties,
      rangeId: isolated && selection.linkId ? selection.linkId : crypto.randomUUID() })
  }
  body.customRanges = ranges
  synchronizeSheetCellBodyTextStyles(value, richText)
  const { hyperlinkTooltip: _tip, ...rest } = cell.metadata ?? {}
  return { ...cell, hyperlink: null, richText, metadata: { ...rest, publicBody: value } }
}


/** A partial text edit releases the whole-cell link. Materialize its picture
 * targets before rebasing the public runs, so an unselected picture stays linked. */
export function synchronizeSheetLinkBody(cell: SpreadsheetCell, metadata: Entry, before: string, after: string,
  richText: SpreadsheetCell['richText'], span?: { start: number; end: number }): void {
  if (!cell.metadata?.publicBody && !(cell.image && span && cell.hyperlink)) return
  const saved = editableBody({ ...cell, metadata })
  if (!saved?.body) return
  const body = saved.body
  if (span && cell.hyperlink) {
    const ranges = Array.isArray(body.customRanges) ? [...body.customRanges] : []
    const links = sheetBodyPictureLinks(body), tooltip = cell.metadata?.hyperlinkTooltip
    for (const block of body.customBlocks ?? []) {
      if (links.has(block.startIndex) || body.dataStream[block.startIndex] !== '\u0008') continue
      ranges.push({ rangeType: 0, rangeId: crypto.randomUUID(), startIndex: block.startIndex, endIndex: block.startIndex,
        properties: { url: cell.hyperlink, ...(typeof tooltip === 'string' ? { tooltip } : {}) } })
    }
    body.customRanges = ranges
  }
  if (before !== after) {
    const start = span?.start ?? 0, end = span?.end ?? before.length
    spliceSheetBodyLabel(body, before, start, end, after.slice(start, after.length - (before.length - end)))
  }
  if (!span && Array.isArray(body.customRanges)) body.customRanges = body.customRanges.filter(raw => record(raw).rangeType !== 0)
  synchronizeSheetCellBodyTextStyles(saved, richText)
  metadata.publicBody = saved
}
