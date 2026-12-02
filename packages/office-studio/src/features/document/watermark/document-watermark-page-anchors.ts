import type { DocumentModel } from '../../../domain/model'
import type { DocumentWatermarkModel } from '../../../domain/document-watermark'
import type { DocumentLayout, LayoutLine } from '../layout/document-layout-types'
import { createTextMeasurer } from '../layout/document-layout'
import { prepareDocumentTextLayout } from '../layout/document-text-preparation'
import { DocumentFontRegistry } from '../fonts/document-font-registry'
import { findDocumentBlock, runText } from '../model/document-model'
import { isDocumentTextBlock } from '../model/document-structural-blocks'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentModelForBlockHost } from '../services/document-block-host'
import { prepareDocumentOutputFonts } from '../services/document-output-fonts'
import { assertDocumentWatermarkPreparation, DocumentWatermarkPreparationError, type DocumentWatermarkPreparationOptions } from './document-watermark-preparation'
import { documentWatermarkRulesForPage } from './document-watermark'
import { documentWatermarkTableFlowForLine, type DocumentWatermarkTableContinuation } from './document-watermark-table-flow'
import { documentWatermarkSingleOwnerBlocks } from './document-watermark-native-owner'
import { documentWatermarkPlacementDelta } from './document-watermark-placement'

export interface DocumentWatermarkPageAnchor {
  ruleId: string; pageIndex: number; sectionId: string; width: number; height: number
  blockId: string; offset: number; owner: 'document' | 'footnotes' | 'endnotes'
  blockKind?: 'text' | 'image' | 'divider'
  /** Top of the actual source line in this physical page. Native controls and
   * note stories retain one owner and anchor their drawings to this line. */
  lineTop?: number
  tableContinuation?: DocumentWatermarkTableContinuation
  /** A native source bookmark and an IF/PAGE/PAGEREF header field preserve
   * the complete note/control identity while Word paginates its source. */
  carrier?: 'headerPageField'
  headerStory?: 'header' | 'firstPageHeader' | 'evenPageHeader'
  pageNumber?: number
  /** Translation of the one prepared tile, in current page CSS pixels. */
  watermarkOffsetX?: number
  watermarkOffsetY?: number
}
export interface DocumentWatermarkPageAnchorPlan {
  anchors: DocumentWatermarkPageAnchor[]
  /** A native header variant is exact only if every current physical page
   * that consumes that section/story belongs to the requested page scope. */
  headerScopes?: Array<{ ruleId: string; sectionId: string; story: 'header' | 'firstPageHeader' | 'evenPageHeader'; pageIndices: number[]; width: number; height: number }>
  blankPages?: Array<{ ruleId: string; pageIndex: number; sectionId: string; width: number; height: number; pageNumber: number; followingPageNumber: number; watermarkOffsetX?: number; watermarkOffsetY?: number }>
  /** Missing source positions remain explicit; a conditional field requires
   * a real source bookmark, never a guessed printed PAGE number. */
  unprojectedPages: Array<{ ruleId: string; pageIndex: number; reason: string }>
}
export function documentWatermarkPageAnchors(model: DocumentModel, author: DocumentWatermarkModel, layout: DocumentLayout): DocumentWatermarkPageAnchorPlan {
  const anchors: DocumentWatermarkPageAnchor[] = [], unprojectedPages: DocumentWatermarkPageAnchorPlan['unprojectedPages'] = []
  const headerScopes: NonNullable<DocumentWatermarkPageAnchorPlan['headerScopes']> = []
  const blankPages: NonNullable<DocumentWatermarkPageAnchorPlan['blankPages']> = []
  const singleOwners = new WeakMap<DocumentModel, Set<string>>()
  const conditionalOwner = (scoped: DocumentModel, blockId: string, note: boolean) => {
    if (note) return true
    let ids = singleOwners.get(scoped)
    if (!ids) { ids = documentWatermarkSingleOwnerBlocks(scoped); singleOwners.set(scoped, ids) }
    return ids.has(blockId)
  }
  const stories = new Map(layout.pageHeaderFooters.map(story => [story.page, story]))
  type HeaderGroup = { sectionId: string; story: 'header' | 'firstPageHeader' | 'evenPageHeader'; pages: DocumentLayout['pages'] }
  const groups = new Map<string, HeaderGroup>()
  for (const page of layout.pages) {
    const owner = stories.get(page.index)
    if (!owner || page.isParityBlank || owner.headerStory !== 'header' && owner.headerStory !== 'firstPageHeader' && owner.headerStory !== 'evenPageHeader') continue
    const key = `${owner.sectionId}/${owner.headerStory}`
    const group: HeaderGroup = groups.get(key) ?? { sectionId: owner.sectionId, story: owner.headerStory, pages: [] }
    group.pages.push(page); groups.set(key, group)
  }
  const anchorFor = (line: LayoutLine) => {
    if (line.repeatedHeader || line.host?.kind === 'story' || line.host?.kind === 'noteDecoration') return undefined
    const scoped = line.host ? documentModelForBlockHost(model, line.host) : model, id = line.target.cellBlockId ?? line.target.blockId
    const block = findDocumentBlock(scoped, id)
    // The native structure planner retains authored child paragraph IDs in
    // its table projection, including columns, Code and decorated containers.
    if (!block || !isDocumentTextBlock(block)) return undefined
    const text = runText(block.runs), offset = line.start
    const tableContinuation = documentWatermarkTableFlowForLine(scoped, layout, line)
    if (!isDocumentTextBoundary(text, offset)) return undefined
    const page = layout.pages[line.page]
    if (!page || !Number.isFinite(line.y - page.y)) return undefined
    return { blockId: id, offset, owner: line.host?.kind === 'note' ? line.host.noteKind === 'footnote' ? 'footnotes' as const : 'endnotes' as const : 'document' as const,
      lineTop: line.y - page.y,
      ...(tableContinuation ? { tableContinuation } : {}),
      ...(conditionalOwner(scoped, id, line.host?.kind === 'note') ? { carrier: 'headerPageField' as const } : {}) }
  }
  let objectsPlanned = 0
  for (const rule of author.rules) if (rule.scope.kind === 'pages' || rule.placement) {
    const scope = rule.scope
    const covered = new Set<number>()
    for (const group of scope.kind === 'pages' && !rule.placement ? groups.values() : []) {
      if (scope.kind !== 'pages') continue
      const first = group.pages[0]!
      if (rule.headerStories && !rule.headerStories.includes(group.story) || !group.pages.every(page =>
        page.index + 1 >= scope.startPage && page.index + 1 <= scope.endPage && page.width === first.width && page.height === first.height)) continue
      const pageIndices = group.pages.map(page => page.index)
      objectsPlanned += pageIndices.length
      if (objectsPlanned > 4096) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印物理页投影超过4096页对象预算。')
      headerScopes.push({ ruleId: rule.id, sectionId: group.sectionId, story: group.story, pageIndices, width: first.width, height: first.height })
      pageIndices.forEach(index => covered.add(index))
    }
    for (const page of layout.pages) {
    if (!documentWatermarkRulesForPage({ ...model, watermark: author }, page, undefined, layout.pages).some(candidate => candidate.id === rule.id)) continue
    if (page.isParityBlank) continue
    const headerStory = stories.get(page.index)?.headerStory
    if (rule.headerStories && (page.isParityBlank || headerStory !== 'header' && headerStory !== 'firstPageHeader' && headerStory !== 'evenPageHeader' || !rule.headerStories.includes(headerStory))) continue
    if (covered.has(page.index)) continue
    const lines = [...(layout.pageContent[page.index]?.lines ?? []), ...(layout.auxiliaryContent ?? []).filter(content => content.page === page.index && content.host.kind === 'note').flatMap(content => content.lines)]
      .sort((a, b) => a.y - b.y || a.x - b.x || a.start - b.start)
    const content = layout.pageContent[page.index]
    const auxiliary = (layout.auxiliaryContent ?? []).filter(content => content.page === page.index && content.host.kind === 'note')
    const objects = [...(content?.images ?? []), ...(content?.dividers ?? []), ...auxiliary.flatMap(content => [...content.images, ...content.dividers])]
      .filter(object => !('repeatedHeader' in object && object.repeatedHeader) && (!object.host || object.host.kind === 'note'))
      .sort((a, b) => a.y - b.y || a.x - b.x)
    const objectAnchor = () => {
      for (const object of objects) {
        if (!object.blockId) continue
        const scoped = object.host ? documentModelForBlockHost(model, object.host) : model
        const block = findDocumentBlock(scoped, object.blockId)
        if (block?.type !== 'image' && block?.type !== 'divider') continue
        const tableContinuation = documentWatermarkTableFlowForLine(scoped, layout,
          { target: { blockId: block.id }, page: object.page, host: object.host })
        return { blockId: block.id, offset: 0, blockKind: block.type, lineTop: object.y - page.y,
          ...(tableContinuation ? { tableContinuation } : {}),
          ...(conditionalOwner(scoped, block.id, object.host?.kind === 'note') ? { carrier: 'headerPageField' as const } : {}),
          owner: object.host?.kind === 'note' ? object.host.noteKind === 'footnote' ? 'footnotes' as const : 'endnotes' as const : 'document' as const }
      }
      return undefined
    }
    let anchor = page.isParityBlank ? undefined : lines.filter(line => line.start === 0).map(anchorFor).find(Boolean)
      ?? objectAnchor() ?? lines.filter(line => line.start > 0).map(anchorFor).find(Boolean)
    if (anchor && rule.placement) anchor = { ...anchor, carrier: 'headerPageField' }
    if (++objectsPlanned > 4096) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印物理页投影超过4096页对象预算。')
    if (anchor) {
      if (anchor.carrier && headerStory !== 'header' && headerStory !== 'firstPageHeader' && headerStory !== 'evenPageHeader') {
        throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '原生续页水印缺少当前节的页眉字段宿主。')
      }
      const conditional: Pick<DocumentWatermarkPageAnchor, 'headerStory' | 'pageNumber'> = {}
      if (anchor.carrier && (headerStory === 'header' || headerStory === 'firstPageHeader' || headerStory === 'evenPageHeader')) {
        conditional.headerStory = headerStory; conditional.pageNumber = page.pageNumber
      }
      const delta = rule.placement ? documentWatermarkPlacementDelta(model, rule, page, layout) : undefined
      anchors.push({ ruleId: rule.id, pageIndex: page.index, sectionId: stories.get(page.index)?.sectionId ?? page.sectionId, width: page.width, height: page.height, ...anchor, ...conditional,
        ...(delta ? { watermarkOffsetX: delta.x, watermarkOffsetY: delta.y } : {}) })
    }
    else unprojectedPages.push({ ruleId: rule.id, pageIndex: page.index, reason: page.isParityBlank ? 'parityBlank'
      : lines.some(line => !line.repeatedHeader && line.start > 0 && (!line.host || line.host.kind === 'note')) ? 'continuationOnly' : 'noNativeTextAnchor' })
    }
  }
  for (const page of layout.pages) {
    if (!page.isParityBlank) continue
    const following = layout.pages[page.index + 1]
    if (!following || following.isParityBlank || following.sectionId !== page.sectionId || !model.blocks.some(block => block.type === 'sectionBreak' && block.id === page.sectionId)) {
      throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '自动空白页缺少可复查的原生分节边界。')
    }
    for (const rule of documentWatermarkRulesForPage({ ...model, watermark: author }, page)) {
      if (++objectsPlanned > 4096) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印物理页投影超过4096页对象预算。')
      const delta = rule.placement ? documentWatermarkPlacementDelta(model, rule, page, layout) : undefined
      blankPages.push({ ruleId: rule.id, pageIndex: page.index, sectionId: page.sectionId, width: page.width, height: page.height,
        pageNumber: page.pageNumber, followingPageNumber: following.pageNumber, ...(delta ? { watermarkOffsetX: delta.x, watermarkOffsetY: delta.y } : {}) })
    }
  }
  return { anchors, unprojectedPages, ...(headerScopes.length ? { headerScopes } : {}), ...(blankPages.length ? { blankPages } : {}) }
}
export async function prepareDocumentWatermarkPageAnchors(model: DocumentModel, author: DocumentWatermarkModel, options: DocumentWatermarkPreparationOptions): Promise<DocumentWatermarkPageAnchorPlan> {
  assertDocumentWatermarkPreparation(options)
  if (!author.rules.length) return { anchors: [], unprojectedPages: [] }
  const host = document, registry = new DocumentFontRegistry(host)
  try {
    const fonts = await registry.prepare(model, { signal: options.signal, deadline: options.deadline, isCurrent: options.isCurrent, maximumBytes: options.maxWorkingBytes })
    await prepareDocumentOutputFonts(model, { ...options, hostDocument: host, resolveFont: fonts.resolveFont })
    assertDocumentWatermarkPreparation(options)
    const layout = await prepareDocumentTextLayout(model, createTextMeasurer(host, true), { documentId: model.id ?? 'docs-watermark-export',
      modelRevision: 0, signal: options.signal, deadline: options.deadline, isCurrent: options.isCurrent, fonts }), result = documentWatermarkPageAnchors(model, author, layout)
    await new Promise<void>(resolve => setTimeout(resolve, 0)); assertDocumentWatermarkPreparation(options)
    return result
  } finally { registry.dispose() }
}
