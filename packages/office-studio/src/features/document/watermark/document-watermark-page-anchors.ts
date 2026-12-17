import { DocBlockType, DocHostKind, DocNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentWatermarkModel } from '../../../domain/document-watermark'
import type { DocumentLayout, LayoutLine, LayoutImage, LayoutDivider, LayoutPage } from '../layout/document-layout-types'
import { createTextMeasurer } from '../layout/document-layout'
import { prepareDocumentTextLayout } from '../layout/document-text-preparation'
import { DocumentFontRegistry } from '../fonts/document-font-registry'
import { findDocumentBlock, runText } from '../model/document-model'
import { isDocumentTextBlock } from '../model/document-structural-blocks'
import { isDocumentTextBoundary } from '../model/document-story'
import { documentModelForBlockHost } from '../services/document-block-host'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { prepareDocumentOutputFonts } from '../services/document-output-fonts'
import { assertDocumentWatermarkPreparation, DocumentWatermarkPreparationError, type DocumentWatermarkPreparationOptions } from './document-watermark-preparation'
import { documentWatermarkRulesForPage } from './document-watermark'
import { documentWatermarkTableFlowForLine, documentWatermarkTablePageContinuations, type DocumentWatermarkTableContinuation } from './document-watermark-table-flow'
import { documentWatermarkSingleOwnerBlocks, documentWatermarkTableHasSingleOwner } from './document-watermark-native-owner'
import { documentWatermarkPlacementDelta } from './document-watermark-placement'
import { documentWatermarkBreakPageSource, documentWatermarkBreakAdjustments, type DocumentWatermarkBreakSource, type DocumentWatermarkBreakAdjustment } from './document-watermark-break-flow'
import { documentWatermarkStructurePageSource, type DocumentWatermarkStructureSource } from './document-watermark-structural-flow'
import { documentWatermarkNoteDecorationPageSource, type DocumentWatermarkNoteDecorationSource } from './document-watermark-note-decoration-flow'
import { documentWatermarkPageFlowCuts, type DocumentWatermarkPageFlowCut } from './document-watermark-page-flow-cuts'
import { documentWatermarkNoteReferenceResolver, type DocumentWatermarkNoteReferenceSource } from './document-watermark-note-reference-source'
import { documentWatermarkNoteDecorationProjections, type DocumentWatermarkNoteDecorationProjection } from './document-watermark-note-decoration-projection'
import { documentHasAuthoredNotePageBreaks, documentWatermarkNoteBreakProjections, type DocumentWatermarkNoteBreakProjection } from './document-watermark-note-break-projection'

export interface DocumentWatermarkPageAnchor {
  ruleId: string; pageIndex: number; sectionId: string; width: number; height: number
  blockId: string; offset: number; owner: 'document' | 'footnotes' | 'endnotes'
  blockKind?: 'text' | 'image' | 'divider' | 'table' | 'break' | 'structure'
  breakSource?: DocumentWatermarkBreakSource
  structureSource?: DocumentWatermarkStructureSource
  noteDecorationSource?: DocumentWatermarkNoteDecorationSource
  noteReferenceSource?: DocumentWatermarkNoteReferenceSource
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
  breakAdjustments?: DocumentWatermarkBreakAdjustment[]
  flowCuts?: DocumentWatermarkPageFlowCut[]
  noteDecorationProjections?: DocumentWatermarkNoteDecorationProjection[]
  noteBreakProjections?: DocumentWatermarkNoteBreakProjection[]
  /** Missing source positions remain explicit; a conditional field requires
   * a real source bookmark, never a guessed printed PAGE number. */
  unprojectedPages: Array<{ ruleId: string; pageIndex: number; reason: string }>
}
export type DocumentWatermarkSourceAnchor = Pick<DocumentWatermarkPageAnchor, 'blockId' | 'offset' | 'owner' | 'blockKind' | 'lineTop' | 'tableContinuation' | 'carrier' | 'breakSource' | 'structureSource' | 'noteDecorationSource'>
export function documentWatermarkPageAnchors(model: DocumentModel, author: DocumentWatermarkModel, layout: DocumentLayout): DocumentWatermarkPageAnchorPlan {
  if (layout.inspectionHost) throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '独立辅助内容检查页不能代替文档的物理输出分页。')
  const noteBreakProjections = documentWatermarkNoteBreakProjections(model, layout)
  if (!author.rules.length) return { anchors: [], unprojectedPages: [],
    ...(noteBreakProjections.length ? { noteBreakProjections } : {}) }
  const anchors: DocumentWatermarkPageAnchor[] = [], unprojectedPages: DocumentWatermarkPageAnchorPlan['unprojectedPages'] = []
  const noteReferenceSourceFor = documentWatermarkNoteReferenceResolver(model, layout)
  const headerScopes: NonNullable<DocumentWatermarkPageAnchorPlan['headerScopes']> = []
  const blankPages: NonNullable<DocumentWatermarkPageAnchorPlan['blankPages']> = []
  const singleOwners = new WeakMap<DocumentModel, Set<string>>()
  const tableOwners = new WeakMap<DocumentModel, Map<string, boolean>>()
  const conditionalOwner = (scoped: DocumentModel, blockId: string, note: boolean, tableId?: string) => {
    if (note) return true
    let ids = singleOwners.get(scoped)
    if (!ids) { ids = documentWatermarkSingleOwnerBlocks(scoped); singleOwners.set(scoped, ids) }
    if (ids.has(blockId)) return true
    if (!tableId) return false
    let tables = tableOwners.get(scoped)
    if (!tables) { tables = new Map(); tableOwners.set(scoped, tables) }
    let single = tables.get(tableId)
    if (single === undefined) { single = documentWatermarkTableHasSingleOwner(scoped, tableId, ids); tables.set(tableId, single) }
    return single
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
  const anchorFor = (line: LayoutLine): DocumentWatermarkSourceAnchor | undefined => {
    if (line.repeatedHeader || line.host?.kind === DocHostKind.Story || line.host?.kind === DocHostKind.NoteDecoration) return undefined
    const scoped = line.host ? documentModelForBlockHost(model, line.host) : model, id = line.target.cellBlockId ?? line.target.blockId
    const block = findDocumentBlock(scoped, id)
    // The native structure planner retains authored child paragraph IDs in
    // its table projection, including columns, Code and decorated containers.
    if (!block || !isDocumentTextBlock(block)) return undefined
    const text = runText(block.runs), offset = line.start
    const tableContinuation = documentWatermarkTableFlowForLine(scoped, layout, line)
    if (!isDocumentTextBoundary(text, offset)) return undefined
    const page = layout.pages.find(page => page.index === line.page)
    if (!page || !Number.isFinite(line.y - page.y)) return undefined
    return { blockId: id, offset, owner: line.host?.kind === DocHostKind.Note ? line.host.noteKind === DocNoteKind.Footnote ? 'footnotes' as const : 'endnotes' as const : 'document' as const,
      lineTop: line.y - page.y,
      ...(tableContinuation ? { tableContinuation } : {}),
      ...(conditionalOwner(scoped, id, line.host?.kind === DocHostKind.Note, tableContinuation?.tableId) ? { carrier: 'headerPageField' as const } : {}) }
  }
  const anchorForObject = (object: LayoutImage | LayoutDivider, page: LayoutPage): DocumentWatermarkSourceAnchor | undefined => {
    if (!object.blockId || 'repeatedHeader' in object && object.repeatedHeader || object.host && object.host.kind !== DocHostKind.Note) return undefined
    const scoped = object.host ? documentModelForBlockHost(model, object.host) : model
    const block = findDocumentBlock(scoped, object.blockId)
    if (block?.type !== DocBlockType.Image && block?.type !== DocBlockType.Divider) return undefined
    const tableContinuation = documentWatermarkTableFlowForLine(scoped, layout, { target: { blockId: block.id }, page: object.page, host: object.host })
    return { blockId: block.id, offset: 0, blockKind: block.type, lineTop: object.y - page.y,
      ...(tableContinuation ? { tableContinuation } : {}),
      ...(conditionalOwner(scoped, block.id, object.host?.kind === DocHostKind.Note, tableContinuation?.tableId) ? { carrier: 'headerPageField' as const } : {}),
      owner: object.host?.kind === DocHostKind.Note ? object.host.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes' : 'document' }
  }
  const sourceOnNotePage = (index: number, host: Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>): DocumentWatermarkSourceAnchor | undefined => {
    const page = layout.pages.find(page => page.index === index)
    if (!page) return undefined
    const contents = (layout.auxiliaryContent ?? []).filter(content => content.page === index && sameDocumentBlockHost(content.host, host))
    const lines = contents.flatMap(content => content.lines).sort((left, right) => left.y - right.y || left.x - right.x || left.start - right.start)
    const objects = contents.flatMap(content => [...content.images, ...content.dividers]).sort((left, right) => left.y - right.y || left.x - right.x)
    const scoped = documentModelForBlockHost(model, host)
    const table = documentWatermarkTablePageContinuations(scoped, layout, index, host).sort((left, right) => left.lineTop - right.lineTop)[0]
    return lines.filter(line => line.start === 0).map(anchorFor).find(Boolean)
      ?? objects.map(object => anchorForObject(object, page)).find(Boolean)
      ?? lines.filter(line => line.start > 0).map(anchorFor).find(Boolean)
      ?? (table ? { blockId: table.tableContinuation.tableId, offset: 0, blockKind: 'table' as const, lineTop: table.lineTop,
        tableContinuation: table.tableContinuation, carrier: 'headerPageField' as const,
        owner: host.noteKind === DocNoteKind.Footnote ? 'footnotes' as const : 'endnotes' as const } : undefined)
      ?? documentWatermarkBreakPageSource(model, layout, index, host) ?? documentWatermarkStructurePageSource(model, layout, index, host)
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
    const lines = [...(layout.pageContent[page.index]?.lines ?? []), ...(layout.auxiliaryContent ?? []).filter(content => content.page === page.index && content.host.kind === DocHostKind.Note).flatMap(content => content.lines)]
      .sort((a, b) => a.y - b.y || a.x - b.x || a.start - b.start)
    const content = layout.pageContent[page.index]
    const auxiliary = (layout.auxiliaryContent ?? []).filter(content => content.page === page.index && content.host.kind === DocHostKind.Note)
    const objects = [...(content?.images ?? []), ...(content?.dividers ?? []), ...auxiliary.flatMap(content => [...content.images, ...content.dividers])]
      .filter(object => !('repeatedHeader' in object && object.repeatedHeader) && (!object.host || object.host.kind === DocHostKind.Note))
      .sort((a, b) => a.y - b.y || a.x - b.x)
    const objectAnchor = (): DocumentWatermarkSourceAnchor | undefined => {
      for (const object of objects) {
        const anchor = anchorForObject(object, page)
        if (anchor) return anchor
      }
      return undefined
    }
    const tableAnchor = (): DocumentWatermarkSourceAnchor | undefined => {
      const candidates: DocumentWatermarkSourceAnchor[] = []
      const collect = (scoped: DocumentModel, host?: LayoutLine['host']) => {
        for (const { tableContinuation, lineTop } of documentWatermarkTablePageContinuations(scoped, layout, page.index, host)) {
          // A table source position is a physical row cut, not a text offset.
          // Native IO must create its real fragment boundary before using a
          // conditional header bookmark; offset zero is never PAGEREF proof.
          candidates.push({ blockId: tableContinuation.tableId, offset: 0, blockKind: 'table', lineTop, tableContinuation,
            owner: host?.kind === DocHostKind.Note ? host.noteKind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes' : 'document',
            ...(conditionalOwner(scoped, tableContinuation.tableId, host?.kind === DocHostKind.Note, tableContinuation.tableId)
              ? { carrier: 'headerPageField' as const } : {}) })
        }
      }
      collect(model)
      const noteHosts = new Set<string>()
      for (const content of auxiliary) {
        const host = content.host
        if (host.kind !== DocHostKind.Note) continue
        const key = `${host.noteKind}/${host.noteId}`
        if (noteHosts.has(key)) continue
        noteHosts.add(key)
        collect(documentModelForBlockHost(model, host), host)
      }
      return candidates.sort((left, right) => (left.lineTop ?? Infinity) - (right.lineTop ?? Infinity))[0]
    }
    let anchor = page.isParityBlank ? undefined : lines.filter(line => line.start === 0).map(anchorFor).find(Boolean)
      ?? objectAnchor() ?? lines.filter(line => line.start > 0).map(anchorFor).find(Boolean) ?? tableAnchor()
      ?? documentWatermarkBreakPageSource(model, layout, page.index) ?? documentWatermarkStructurePageSource(model, layout, page.index)
      ?? documentWatermarkNoteDecorationPageSource(model, layout, page.index, sourceOnNotePage)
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
      const prepared = { ruleId: rule.id, pageIndex: page.index, sectionId: stories.get(page.index)?.sectionId ?? page.sectionId, width: page.width, height: page.height, ...anchor, ...conditional,
        ...(delta ? { watermarkOffsetX: delta.x, watermarkOffsetY: delta.y } : {}) }
      const noteReferenceSource = noteReferenceSourceFor(prepared)
      anchors.push({ ...prepared, ...(noteReferenceSource ? { noteReferenceSource } : {}) })
    }
    else unprojectedPages.push({ ruleId: rule.id, pageIndex: page.index, reason: page.isParityBlank ? 'parityBlank'
      : lines.some(line => !line.repeatedHeader && line.start > 0 && (!line.host || line.host.kind === DocHostKind.Note)) ? 'continuationOnly' : 'noNativeTextAnchor' })
    }
  }
  for (const page of layout.pages) {
    if (!page.isParityBlank) continue
    const following = layout.pages[page.index + 1]
    if (!following || following.isParityBlank || following.sectionId !== page.sectionId || !model.blocks.some(block => block.type === DocBlockType.SectionBreak && block.id === page.sectionId)) {
      throw new DocumentWatermarkPreparationError('COMPUTE_TASK_FAILED', '自动空白页缺少可复查的原生分节边界。')
    }
    for (const rule of documentWatermarkRulesForPage({ ...model, watermark: author }, page)) {
      if (++objectsPlanned > 4096) throw new DocumentWatermarkPreparationError('WASM_MEMORY_LIMIT', '文档水印物理页投影超过4096页对象预算。')
      const delta = rule.placement ? documentWatermarkPlacementDelta(model, rule, page, layout) : undefined
      blankPages.push({ ruleId: rule.id, pageIndex: page.index, sectionId: page.sectionId, width: page.width, height: page.height,
        pageNumber: page.pageNumber, followingPageNumber: following.pageNumber, ...(delta ? { watermarkOffsetX: delta.x, watermarkOffsetY: delta.y } : {}) })
    }
  }
  const breakAdjustments = documentWatermarkBreakAdjustments(model, layout)
  const flowCuts = documentWatermarkPageFlowCuts(model, layout, anchors)
  const noteDecorationProjections = documentWatermarkNoteDecorationProjections(model, layout, anchors)
  return { anchors, unprojectedPages, ...(headerScopes.length ? { headerScopes } : {}), ...(blankPages.length ? { blankPages } : {}),
    ...(breakAdjustments.length ? { breakAdjustments } : {}), ...(flowCuts.length ? { flowCuts } : {}),
    ...(noteDecorationProjections.length ? { noteDecorationProjections } : {}),
    ...(noteBreakProjections.length ? { noteBreakProjections } : {}) }
}
export async function prepareDocumentWatermarkPageAnchors(model: DocumentModel, author: DocumentWatermarkModel, options: DocumentWatermarkPreparationOptions): Promise<DocumentWatermarkPageAnchorPlan> {
  assertDocumentWatermarkPreparation(options)
  if (!author.rules.length && !documentHasAuthoredNotePageBreaks(model)) return { anchors: [], unprojectedPages: [] }
  const host = document, registry = new DocumentFontRegistry(host)
  try {
    const fonts = await registry.prepare(model, { signal: options.signal, deadline: options.deadline, isCurrent: options.isCurrent, maximumBytes: options.maxWorkingBytes })
    await prepareDocumentOutputFonts(model, { ...options, hostDocument: host, resolveFont: fonts.resolveFont })
    assertDocumentWatermarkPreparation(options)
    const layout = await prepareDocumentTextLayout(model, createTextMeasurer(host, true), { ...options, documentId: model.id ?? 'docs-watermark-export',
      modelRevision: 0, signal: options.signal, deadline: options.deadline, isCurrent: options.isCurrent, fonts }), result = documentWatermarkPageAnchors(model, author, layout)
    await new Promise<void>(resolve => setTimeout(resolve, 0)); assertDocumentWatermarkPreparation(options)
    return result
  } finally { registry.dispose() }
}
