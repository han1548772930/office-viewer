import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentWatermarkPlacement, DocumentWatermarkPositionAxis, DocumentWatermarkRule } from '../../../domain/document-watermark'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import type { SheetWatermarkModel } from '../../../domain/sheet-watermark'
import type { DocumentLayout, LayoutLine, LayoutPage, LayoutRect } from '../layout/document-layout-types'
import { resolveSectionHeaderFooter } from '../services/section-header-footer'
import { isDocumentTextBlock, visitDocumentBlocks } from '../model/document-structural-blocks'
import { runText } from '../model/document-model'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentBookmarkMetadata, setDocumentBookmarks, type DocumentBookmark } from '../model/document-bookmark-anchors'
import { resolveDocumentBlockHost } from '../services/document-block-host'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { documentVisualCaretForPoint } from '../layout/document-visual-caret'
import { documentSectionIds } from '../services/section-header-footer'

function invalid(): never { throw new TypeError('DOC_WATERMARK_PLACEMENT_INVALID: 原生水印定位配置无效。') }
function object(value: unknown, keys: readonly string[]): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || Object.keys(value).some(key => !keys.includes(key))) invalid()
  return value as Record<string, unknown>
}
function number(value: unknown, minimum = -100_000, maximum = 100_000): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < minimum || value > maximum) invalid()
  return value
}
function flag(value: unknown): boolean { if (typeof value !== 'boolean') invalid(); return value }
function axis(value: unknown, horizontal: boolean): DocumentWatermarkPositionAxis {
  const raw = object(value, ['relativeTo', 'align', 'offset']), relativeTo = raw.relativeTo, align = raw.align
  const bases = horizontal ? ['page', 'margin', 'leftMargin', 'rightMargin', 'insideMargin', 'outsideMargin', 'column', 'character']
    : ['page', 'margin', 'topMargin', 'bottomMargin', 'insideMargin', 'outsideMargin', 'paragraph', 'line']
  if (typeof relativeTo !== 'string' || !bases.includes(relativeTo) || typeof align !== 'string' || !['absolute', 'start', 'center', 'end', 'inside', 'outside'].includes(align)) invalid()
  return { relativeTo: relativeTo as DocumentWatermarkPositionAxis['relativeTo'], align: align as DocumentWatermarkPositionAxis['align'], offset: number(raw.offset) }
}
export function normalizeDocumentWatermarkPlacement(value: unknown): DocumentWatermarkPlacement {
  const raw = object(value, ['width', 'height', 'baseX', 'baseY', 'horizontal', 'vertical', 'mirrorMargins', 'gutter', 'gutterAtTop', 'bidi', 'source'])
  const result: DocumentWatermarkPlacement = { width: number(raw.width, 1), height: number(raw.height, 1), baseX: number(raw.baseX), baseY: number(raw.baseY),
    horizontal: axis(raw.horizontal, true), vertical: axis(raw.vertical, false), mirrorMargins: flag(raw.mirrorMargins),
    gutter: number(raw.gutter, 0), gutterAtTop: flag(raw.gutterAtTop), bidi: flag(raw.bidi) }
  if (raw.source !== undefined) {
    const source = object(raw.source, ['paragraphIndex', 'offset', 'blockId']), paragraphIndex = number(source.paragraphIndex, 0, 1_000_000), offset = number(source.offset, 0, 1_000_000)
    if (!Number.isSafeInteger(paragraphIndex) || !Number.isSafeInteger(offset) || source.blockId !== undefined && (typeof source.blockId !== 'string' || !source.blockId || source.blockId.length > 512)) invalid()
    result.source = { paragraphIndex, offset, ...(source.blockId === undefined ? {} : { blockId: source.blockId as string }) }
  }
  if ([result.horizontal.relativeTo, result.vertical.relativeTo].some(base => ['character', 'column', 'line', 'paragraph'].includes(base)) && !result.source) invalid()
  return result
}
export function documentWatermarkSourceParagraphs(blocks: readonly DocumentBlock[]): DocumentBlock[] {
  const paragraphs: DocumentBlock[] = []
  visitDocumentBlocks(blocks, block => { if (isDocumentTextBlock(block)) paragraphs.push(block) })
  return paragraphs
}
function placementViews(model: DocumentModel, rule: DocumentWatermarkRule) {
  const sections = rule.scope.kind === 'section' ? [rule.scope.sectionId] : documentSectionIds(model), views: ReturnType<typeof resolveDocumentBlockHost>[] = []
  for (const sectionId of sections) {
    const section = resolveSectionHeaderFooter(model, sectionId)
    const stories: Array<'header' | 'firstPageHeader' | 'evenPageHeader'> = rule.headerStories ?? ['header',
      ...(section.differentFirstPage ? ['firstPageHeader' as const] : []), ...(section.differentOddEven ? ['evenPageHeader' as const] : [])]
    for (const story of stories) {
      const view = resolveDocumentBlockHost(model, { kind: 'story', sectionId, story })
      if (!views.some(previous => sameDocumentBlockHost(previous.sourceHost, view.sourceHost))) views.push(view)
      if (views.length > 4096) throw new RangeError('水印来源页眉超过 4096 个宿主预算。')
    }
  }
  return views
}
function bindPlacementView(model: DocumentModel, rule: DocumentWatermarkRule, view: ReturnType<typeof resolveDocumentBlockHost>, single: boolean, repair: boolean): void {
  const source = rule.placement?.source
  if (!source) return
  if (view.sourceHost.kind !== DocHostKind.Story) invalid()
  const story = view.sourceHost.story
  // Legacy/empty stories use the existing migration, so the hidden bookmark
  // names the same actual editable paragraph that the page layout consumes.
  const stored = resolveSectionHeaderFooter(model, view.sourceHost.sectionId)
  if (stored.storyContent?.[story]?.blocks === undefined) model.sectionHeaderFooters = { ...model.sectionHeaderFooters,
    [view.sourceHost.sectionId]: { ...stored, storyContent: { ...stored.storyContent, [story]: view.content } } }
  const paragraphs = documentWatermarkSourceParagraphs(view.content.blocks ?? []), bookmarks = documentBookmarkMetadata(model.metadata)
  const existing = bookmarks.find(bookmark => bookmark.metadata?.officeWatermarkPlacementRuleId === rule.id && sameDocumentBlockHost(bookmark.host, view.sourceHost))
  if (existing && sameDocumentBlockHost(existing.host, view.sourceHost)) {
    const paragraph = paragraphs.find(block => block.id === existing.start.blockId)
    if (paragraph && isDocumentTextBoundary(runText(paragraph.runs), existing.start.offset)) {
      if (single) { source.blockId = paragraph.id; source.offset = existing.start.offset; source.paragraphIndex = paragraphs.indexOf(paragraph) }
      return
    }
  }
  const paragraph = (single && source.blockId ? paragraphs.find(block => block.id === source.blockId) : undefined)
    ?? paragraphs[repair ? Math.min(source.paragraphIndex, Math.max(0, paragraphs.length - 1)) : source.paragraphIndex]
  const offset = repair ? 0 : source.offset
  if (!paragraph || !isDocumentTextBoundary(runText(paragraph.runs), offset)) throw new Error('DOC_WATERMARK_SOURCE_CHANGED: 水印来源段落或字符边界不存在。')
  if (single) { source.blockId = paragraph.id; source.offset = offset; source.paragraphIndex = paragraphs.indexOf(paragraph) }
  const ids = new Set(bookmarks.map(bookmark => bookmark.id)), names = new Set(bookmarks.map(bookmark => bookmark.name.toLowerCase()))
  let index = 0, id = '', name = ''
  do { id = `office-watermark-position-${index}`; name = `_OfficeWatermarkPos_${index++}` } while (ids.has(id) || names.has(name.toLowerCase()))
  const bookmark: DocumentBookmark = { id, name, hidden: true, host: view.sourceHost,
    start: { blockId: paragraph.id, offset }, end: { blockId: paragraph.id, offset },
    metadata: { officeWatermarkPlacementRuleId: rule.id } }
  setDocumentBookmarks(model, [...bookmarks.filter(bookmark => bookmark !== existing), bookmark])
}
export function bindDocumentWatermarkPlacementSource(model: DocumentModel, rule: DocumentWatermarkRule): void {
  if (!rule.placement?.source) return
  const views = placementViews(model, rule)
  for (const view of views) bindPlacementView(model, rule, view, views.length === 1, false)
  if (views.length > 1) delete rule.placement.source.blockId
}
function placementViewSets(model: DocumentModel) {
  const sets = new Map((model.watermark?.rules ?? []).filter(rule => rule.placement?.source).map(rule => [rule.id, placementViews(model, rule)]))
  if ([...sets.values()].reduce((count, views) => count + views.length, 0) > 4096) throw new RangeError('水印来源书签超过 4096 个宿主预算。')
  return sets
}
export function assertDocumentWatermarkPlacementSourcesBudget(model: DocumentModel): void { placementViewSets(model) }
/** Hidden source points participate in the existing text, table, field,
 * clipboard and host bookmark planners. Deleting their paragraph contracts to
 * an actual surviving paragraph in the same header; no stale coordinate is
 * used as a permanent rendering failure. */
export function reconcileDocumentWatermarkPlacementSources(model: DocumentModel): void {
  const rules = model.watermark?.rules ?? [], viewSets = placementViewSets(model)
  const bookmarks = documentBookmarkMetadata(model.metadata), retained = bookmarks.filter(bookmark =>
    typeof bookmark.metadata?.officeWatermarkPlacementRuleId !== 'string'
      || viewSets.get(bookmark.metadata.officeWatermarkPlacementRuleId)?.some(view => sameDocumentBlockHost(bookmark.host, view.sourceHost)))
  if (retained.length !== bookmarks.length) setDocumentBookmarks(model, retained)
  for (const rule of rules) {
    const source = rule.placement?.source
    if (!source) continue
    const views = viewSets.get(rule.id) ?? []
    for (const view of views) bindPlacementView(model, rule, view, views.length === 1, true)
    if (views.length > 1) delete source.blockId
  }
}
function profile(model: SheetWatermarkModel) { return model.type === 'image' ? model.config.image! : model.type === 'text' ? model.config.text! : model.config.userInfo! }
/** Physical parity is deliberately independent of logical page-number resets
 * (ECMA-376 §17.15.1.57). All source boxes come from the existing layout. */
export function documentWatermarkPlacementDelta(model: DocumentModel, rule: DocumentWatermarkRule, page: LayoutPage, layout: DocumentLayout): { x: number; y: number } {
  const placement = rule.placement
  if (!placement) return { x: 0, y: 0 }
  const odd = page.index % 2 === 0, insideStart = odd !== placement.bidi
  let left = page.content.x - page.x, right = page.width - left - page.content.width, top = page.content.y - page.y, bottom = page.height - top - page.content.height
  if (placement.mirrorMargins && !odd) [left, right] = [right, left]
  if (placement.gutterAtTop && !placement.mirrorMargins) top += placement.gutter
  else if (placement.gutter) { if (placement.mirrorMargins ? insideStart : !placement.bidi) left += placement.gutter; else right += placement.gutter }
  const margin: LayoutRect = { x: left, y: top, width: page.width - left - right, height: page.height - top - bottom }
  const bases = [placement.horizontal.relativeTo, placement.vertical.relativeTo], needsSource = bases.some(base => ['character', 'column', 'line', 'paragraph'].includes(base))
  let sourceLine: LayoutLine | undefined, paragraphLines: LayoutLine[] = [], sourceColumn: LayoutRect | undefined, sourceOffset = placement.source?.offset ?? 0
  if (needsSource) {
    const owner = layout.pageHeaderFooters.find(story => story.page === page.index), source = placement.source!
    if (!owner) throw new Error('DOC_WATERMARK_SOURCE_CHANGED: 原生水印来源页眉缺少布局。')
    const view = resolveDocumentBlockHost(model, { kind: 'story', sectionId: owner.sectionId, story: owner.headerStory })
    const paragraphs = documentWatermarkSourceParagraphs(view.content.blocks ?? [])
    const storedRule = model.watermark?.rules.find(candidate => candidate.id === rule.id)
    const sameSource = JSON.stringify(storedRule?.placement?.source) === JSON.stringify(source)
      && JSON.stringify(storedRule?.scope) === JSON.stringify(rule.scope) && JSON.stringify(storedRule?.headerStories) === JSON.stringify(rule.headerStories)
    const bookmark = sameSource ? documentBookmarkMetadata(model.metadata).find(bookmark => bookmark.metadata?.officeWatermarkPlacementRuleId === rule.id
      && sameDocumentBlockHost(bookmark.host, view.sourceHost) && paragraphs.some(block => block.id === bookmark.start.blockId)) : undefined
    const endpoint = bookmark?.start ?? source, block = endpoint.blockId ? paragraphs.find(block => block.id === endpoint.blockId) : paragraphs[source.paragraphIndex]
    sourceOffset = endpoint.offset
    const lines = owner.headerBlockLayout?.lines ?? []
    if (block) {
      if (!isDocumentTextBoundary(runText(block.runs), endpoint.offset)) throw new Error('DOC_WATERMARK_SOURCE_CHANGED: 原生水印来源字符边界已失效。')
      paragraphLines = lines.filter(line => (line.target.cellBlockId ?? line.target.blockId) === block.id)
      sourceLine = paragraphLines.find(line => line.start <= endpoint.offset && (endpoint.offset < line.end || line.end === endpoint.offset && line === paragraphLines.at(-1)))
    } else if (!source.blockId && source.offset === 0) {
      const first = lines[0]
      if (first) { sourceLine = first; paragraphLines = [first] }
    }
    if (!sourceLine) throw new Error('DOC_WATERMARK_SOURCE_CHANGED: 原生水印来源段落不在当前页眉中。')
    sourceColumn = owner.headerBlockLayout?.columns?.find(column => sourceLine!.x >= column.x && sourceLine!.x <= column.x + column.width)
      ?? page.sections.flatMap(section => section.columns).find(column => sourceLine!.x >= column.x && sourceLine!.x <= column.x + column.width)
  }
  const band = (base: DocumentWatermarkPositionAxis['relativeTo'], horizontal: boolean): [number, number] => {
    if (base === 'page') return [0, horizontal ? page.width : page.height]
    if (base === 'margin') return horizontal ? [left, page.width - right] : [top, page.height - bottom]
    if (base === 'leftMargin') return [0, left]
    if (base === 'rightMargin') return [page.width - right, page.width]
    if (base === 'topMargin') return [0, top]
    if (base === 'bottomMargin') return [page.height - bottom, page.height]
    if (base === 'insideMargin' || base === 'outsideMargin') {
      const start = (base === 'insideMargin') === insideStart
      return horizontal ? start ? [0, left] : [page.width - right, page.width] : start ? [0, top] : [page.height - bottom, page.height]
    }
    if (base === 'column') { const column = sourceColumn ?? { ...margin, x: page.x + margin.x }; return [column.x - page.x, column.x - page.x + column.width] }
    if (base === 'paragraph') return [Math.min(...paragraphLines.map(line => line.y)) - page.y, Math.max(...paragraphLines.map(line => line.y + line.height)) - page.y]
    if (base === 'line') return [sourceLine!.y - page.y, sourceLine!.y + sourceLine!.height - page.y]
    const x = documentVisualCaretForPoint(sourceLine!, { offset: sourceOffset }).x
    return [x - page.x, x - page.x]
  }
  const centre = (axis: DocumentWatermarkPositionAxis, horizontal: boolean, extent: number): number => {
    const [start, end] = band(axis.relativeTo, horizontal)
    const alignment = axis.align === 'inside' ? insideStart ? 'start' : 'end' : axis.align === 'outside' ? insideStart ? 'end' : 'start' : axis.align
    return (alignment === 'center' ? (start + end) / 2 : alignment === 'end' ? end - extent / 2 : start + extent / 2) + axis.offset
  }
  const x = centre(placement.horizontal, true, placement.width), y = centre(placement.vertical, false, placement.height), config = profile(rule.watermark)
  const radians = config.rotate * Math.PI / 180, originX = rule.watermark.type === 'image' ? x - placement.width / 2 * Math.cos(radians) + placement.height / 2 * Math.sin(radians) : x,
    originY = rule.watermark.type === 'image' ? y - placement.width / 2 * Math.sin(radians) - placement.height / 2 * Math.cos(radians) : y
  return { x: number(originX - placement.baseX), y: number(originY - placement.baseY) }
}
export function documentWatermarkForPage(model: DocumentModel, rule: DocumentWatermarkRule, page: LayoutPage, layout: DocumentLayout): SheetWatermarkModel {
  const delta = documentWatermarkPlacementDelta(model, rule, page, layout)
  if (!rule.placement) return rule.watermark
  const config = profile(rule.watermark)
  return { ...rule.watermark, config: { ...rule.watermark.config, [rule.watermark.type]: { ...config, x: number(config.x + delta.x), y: number(config.y + delta.y) } } }
}
