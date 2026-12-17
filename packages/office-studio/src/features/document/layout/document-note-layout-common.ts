import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentCodeConfig, DocumentModel, DocumentStoryContent } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { imageForBlock, tableForBlock, textTargets } from '../model/document-model'
import { isDocumentStructuredBlock, isDocumentTextBlock, visitDocumentBlocks } from '../model/document-structural-blocks'
import { documentColumnMetrics, documentColumnWidths, documentDecoratedBlockInsets, documentInsetFrame } from '../model/document-structural-geometry'
import { documentNoteBodyMarkerCollection } from '../model/document-note-body-marker'
import { migrateDocumentStoryBlocks } from '../model/document-story-blocks'
import { documentDefaultStyle } from '../model/document-default-style'
import { documentModelForBlockHost } from '../services/document-block-host'
import { documentEffectiveSectionSetup } from '../services/document-settings'
import { paragraphListMarkers } from '../model/document-lists'
import { defaultDocumentNoteDecoration, type DocumentNoteDecorationKind } from '../notes/document-note-decorations'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import type { DocumentNoteKind } from '../notes/document-note-types'
import { appendDocumentBlocks } from './document-block-layout'
import { DocumentSectionFlow, type DocumentParagraphDestinationFrame } from './document-section-flow'
import { intersectTableRect, measureDocumentTable, translateTableLine, translateTableRect } from './document-table-measurement'
import { placeBeforeNoteFloats, documentDividerMetrics, documentNoteLabelOverflows, documentNoteLabelBand, documentNotePictureMetrics, documentNotePicturePlacement, documentNoteBlockLabels, measureDocumentNoteImageLabel } from './document-note-image-label'
import { paragraphGeometry } from './document-paragraph-layout'
import { documentParagraphGroupOpening } from './document-pagination-layout'
import { documentTableOpeningHeight } from './document-table-opening'
import { documentPhysicalLineHeight, wrapRuns } from './document-text-layout'
import type { DocumentLayout, DocumentTextLayoutDisplay, LayoutAuxiliaryContent, LayoutMeasurer, LayoutNoteDecoration, LayoutPage, LayoutRect, LayoutPositionedNoteGlyphDisplay } from './document-layout-types'
import { documentShapeLayoutContext } from './document-shape-layout'
import { documentFormCombLayoutContext } from './document-form-comb-layout'
import { documentParagraphDirection } from './document-bidi-line'
import { documentParagraphBorderPlan } from './document-paragraph-border'
import { documentSectionTabDisplay, documentTocLayoutContext } from '../toc/document-toc-layout-context'

export function createDocumentFlowResult(flow: DocumentSectionFlow): DocumentLayout {
  return { width: 0, height: 0, pages: flow.pages, pageContent: [], lines: [], cells: [], images: [], dividers: [], columnSeparators: [],
    pageHeaderFooters: [], headings: [], auxiliaryContent: [], noteDecorations: [] }
}

export function documentNoteReferenceDisplay(labels: ReadonlyMap<string, DocumentNoteLabel>): DocumentTextLayoutDisplay {
  return { references: new Map([...labels.values()].map(label => [label.reference.run.id, {
    noteKind: label.reference.kind, noteId: label.reference.note.id, label: label.label, textStyle: label.reference.note.referenceTextStyle,
  }])) }
}

export function documentNoteBodyDisplay(model: DocumentModel, label: DocumentNoteLabel, references: DocumentTextLayoutDisplay): DocumentTextLayoutDisplay {
  const host: DocumentAuxiliaryBlockHost = { kind: 'note', noteKind: label.reference.kind, noteId: label.reference.note.id }
  references = documentSectionTabDisplay(references, label.reference.sectionId)
  const scoped = documentModelForBlockHost(model, host)
  const baseTextStyle = documentDefaultStyle(model).text
  const positioned = new Map<string, LayoutPositionedNoteGlyphDisplay[]>()
  const native = label.reference.note.metadata?.officeNoteSource
  const layout = native && typeof native === 'object' ? Reflect.get(native, 'bodyMarkerLayout') : undefined
  let explicit = !!layout && typeof layout === 'object' && Reflect.get(layout, 'version') === 1 && Reflect.get(layout, 'complete') === true
  // A native break-only paragraph owns ordinal-zero symbols even though it
  // cannot participate in the list of editable targets.
  visitDocumentBlocks(scoped.blocks, block => {
    if (block.metadata.officeNoteBodyMarkers === undefined) return
    const collection = documentNoteBodyMarkerCollection(block)
    if (!collection) return
    explicit = true
    positioned.set(block.id, label.reference.note.showBodyReference === false ? [] : collection.markers.map(marker => ({
      noteKind: label.reference.kind, noteId: label.reference.note.id, label: label.label, textStyle: label.reference.note.referenceTextStyle,
      baseTextStyle, markerId: marker.id, offset: marker.offset, noteReferenceCount: marker.noteReferenceCount,
      ...(marker.source.officeReviewMarkup === 'insertion' || marker.source.officeReviewMarkup === 'deletion' ? { revision: marker.source.officeReviewMarkup } : {}),
    })))
  })
  if (explicit) return { ...references, leadingLabels: undefined, positionedNoteLabels: positioned }
  const first = scoped.blocks[0], target = textTargets(scoped)[0]
  // DOCX block_body inserts the implicit reference in the first emitted
  // paragraph. A later editable paragraph must not inherit it.
  const owner = first && (isDocumentStructuredBlock(first) || ['table', 'image', 'divider', 'columnBreak', 'pageBreak'].includes(first.type))
    ? first.id : target?.cellBlockId ?? target?.blockId
  return { ...references, leadingLabels: label.reference.note.showBodyReference === false || !owner ? undefined : new Map([
    [owner, { noteKind: label.reference.kind, noteId: label.reference.note.id,
      label: label.label, textStyle: label.reference.note.referenceTextStyle, baseTextStyle }],
  ]) }
}

export function documentNoteFirstHeight(model: DocumentModel, label: DocumentNoteLabel, width: number, maximum: number, measurer: LayoutMeasurer,
  display: DocumentTextLayoutDisplay, frame?: DocumentParagraphDestinationFrame, flow?: DocumentSectionFlow): number {
  const scoped = documentModelForBlockHost(model, { kind: 'note', noteKind: label.reference.kind, noteId: label.reference.note.id })
  return noteOpening(scoped.blocks, width, maximum, measurer, display, frame, flow, paragraphListMarkers(scoped.blocks))
}

/** With no standalone label paragraph the separator must stay with a real
 * opening in the first child, not a synthetic empty line of its container. */
function noteOpening(blocks: readonly DocumentBlock[], width: number, maximum: number, measurer: LayoutMeasurer,
  display: DocumentTextLayoutDisplay, frame: DocumentParagraphDestinationFrame | undefined, flow: DocumentSectionFlow | undefined,
  markers: ReturnType<typeof paragraphListMarkers>, code?: DocumentCodeConfig): number {
  const block = blocks[0]
  if (!block) return 1
  const labelHeight = (marker: { width: number; height: number }, before = 0) => frame
    ? documentNoteLabelBand(frame.column.x, frame.cursor + before, width, marker, frame.obstacles).height : marker.height
  // A table (including projected layout tables) has a separate native
  // paragraph before it. That paragraph may be the only content in the frame.
  if (block.type === DocBlockType.Table || isDocumentStructuredBlock(block)) {
    const prefix = measureDocumentNoteImageLabel(display.leadingLabels?.get(block.id), measurer, undefined, width)
    if (prefix) return labelHeight(prefix)
  }
  if (isDocumentStructuredBlock(block)) {
    const before = block.style.spaceBefore
    const opening = (children: readonly DocumentBlock[], x: number, available: number, left: number, right: number, top: number) => {
      const inner = documentInsetFrame((frame?.column.x ?? 0) + x, available, left, right)
      const child = frame && { ...frame, column: { ...frame.column, ...inner },
        cursor: frame.cursor + before + top }
      return top + noteOpening(children, inner.width, maximum, measurer, display, child, flow, markers, block.code ?? code)
    }
    if (block.type === DocBlockType.Columns && block.columns) {
      const group = block.columns, { horizontalPadding, minHeight } = documentColumnMetrics(group)
      const dimensions = documentColumnWidths(group, width)
      let required = Math.min(minHeight, maximum), x = 0
      for (const [index, column] of group.columns.entries()) {
        const available = dimensions.widths[index]!
        required = Math.max(required, opening(column.blocks, x, available, horizontalPadding, horizontalPadding, 0))
        if (dimensions.stacked) break
        x += available + dimensions.gap
      }
      return before + required
    }
    const { left, right, top } = documentDecoratedBlockInsets(block)
    return before + opening(block.children ?? [], 0, width, left, right, top)
  }
  const table = tableForBlock(block)
  if (table) {
    const measured = measureDocumentTable(block, width, markers, measurer, 0, maximum, display, code)
    return Math.max(1, documentTableOpeningHeight(block, measured, maximum))
  }
  const image = imageForBlock(block)
  if (image) {
    const marker = measureDocumentNoteImageLabel(display.leadingLabels?.get(block.id), measurer, display.positionedNoteLabels?.get(block.id), width)
    const before = block.style.spaceBefore
    if (marker && documentNoteLabelOverflows(block, marker, maximum)) return before + labelHeight(marker.row(0), before)
    const target = frame && { ...frame, cursor: frame.cursor + before }
    const placement = target && marker ? placeBeforeNoteFloats(blocks, 0, display, target, block.style.spaceAfter, maximum,
      obstacles => documentNotePicturePlacement(image, { ...target, obstacles }, target.column.x, width, maximum, block.style.align, marker))
      : documentNotePictureMetrics(image, width, maximum, marker)
    return before + Math.max(1, placement.occupied)
  }
  if (block.type === DocBlockType.Divider || block.type === DocBlockType.PageBreak || block.type === DocBlockType.ColumnBreak) {
    const marker = measureDocumentNoteImageLabel(display.leadingLabels?.get(block.id), measurer, display.positionedNoteLabels?.get(block.id), width)
    if (marker && documentNoteLabelOverflows(block, marker, maximum)) {
      const before = block.type === DocBlockType.Divider ? block.style.spaceBefore : 0
      return before + labelHeight(marker.row(0), before)
    }
    if (block.type === DocBlockType.Divider) {
      const before = block.style.spaceBefore
      if (!marker || !frame) return before + documentDividerMetrics(block, marker?.height ?? 0).height
      const target = { ...frame, cursor: frame.cursor + before }
      return before + placeBeforeNoteFloats(blocks, 0, display, target, block.style.spaceAfter, maximum, obstacles => ({
        occupied: documentDividerMetrics(block, documentNoteLabelBand(target.column.x, target.cursor, width, marker, obstacles).height).height,
      })).occupied
    }
    return marker ? labelHeight(marker) : 1
  }
  if (frame && flow && flow.paginationEnabled && isDocumentTextBlock(block) && !isDocumentStructuredBlock(block)) {
    const opening = documentParagraphGroupOpening(blocks, 0, flow, { markers, measurer, display, code }, frame)
    return Math.max(1, opening.height)
  }
  const geometry = paragraphGeometry(block, markers.get(block.id), width, measurer)
  const lines = wrapRuns(block.runs, geometry.width, measurer, block.style.wordWrap === true, undefined, undefined,
    { ...display, leading: display.leadingLabels?.get(block.id), bodyLabels: display.positionedNoteLabels?.get(block.id) }, { direction: documentParagraphDirection(block), gridMetrics: block.style.snapToGrid === false ? undefined : display.gridMetrics })
  const border = documentParagraphBorderPlan(blocks, 0, display.paragraphBorderTraditional !== false)
  return border.spaceBefore + border.leading + documentPhysicalLineHeight(lines, 0, 0, geometry.markerHeight, block.style, display)
}

/** Decorations use the same block kernel, without creating an ordinary note host. */
export class DocumentNoteDecorationLayout {
  private readonly cache = new Map<string, LayoutNoteDecoration | undefined>()
  private readonly model: DocumentModel;
  private readonly measurer: LayoutMeasurer;
  constructor(model: DocumentModel, measurer: LayoutMeasurer) {
    this.model = model; this.measurer = measurer;
    }

  private content(kind: DocumentNoteKind, decoration: DocumentNoteDecorationKind): DocumentStoryContent | undefined {
    return this.model.noteSettings?.[kind]?.[decoration] ?? defaultDocumentNoteDecoration(this.model, kind, decoration)
  }

  /** Whole stories may exceed one page. The caller chooses a paginated flow instead of discarding or clipping their tail. */
  requiresPagination(kind: DocumentNoteKind, width: number, sectionId: string, available: number): boolean {
    const separator = this.measure(kind, 'separator', width, sectionId)?.height ?? 0
    const continuation = this.measure(kind, 'continuationSeparator', width, sectionId)?.height ?? 0
    const notice = this.measure(kind, 'continuationNotice', width, sectionId)?.height ?? 0
    return Math.max(separator, continuation) + notice >= Math.max(1, available) - 1e-6
  }

  /** All fragments retain the real decoration host and reuse the normal paragraph/table/image kernel. */
  append(flow: DocumentSectionFlow, result: DocumentLayout, kind: DocumentNoteKind, decoration: DocumentNoteDecorationKind, sectionId: string,
    sourceNoteId?: string): LayoutNoteDecoration[] {
    const source = this.content(kind, decoration)
    if (!source) return []
    const host: DocumentAuxiliaryBlockHost = { kind: 'noteDecoration', noteKind: kind, decoration }
    const content = migrateDocumentStoryBlocks(cloneModel(source), [], host, documentDefaultStyle(this.model))
    const laidOut = createDocumentFlowResult(flow)
    appendDocumentBlocks(content.blocks!, flow, laidOut, this.measurer, { textDisplay: { ...documentShapeLayoutContext(this.model), combControls: documentFormCombLayoutContext(this.model), ...documentSectionTabDisplay(documentTocLayoutContext(this.model), sectionId) } })
    const fragments = documentFlowContentFragments(laidOut, flow, host, sectionId).map(fragment => ({
      x: fragment.x, y: fragment.y, width: fragment.width, height: fragment.height, page: fragment.page,
      noteKind: kind, kind: decoration, continuedBefore: fragment.continuedBefore, continuedAfter: fragment.continuedAfter,
      ...(sourceNoteId ? { sourceNoteId } : {}),
      lines: fragment.lines, cells: fragment.cells, images: fragment.images, dividers: fragment.dividers, tableFragments: fragment.tableFragments,
      containers: fragment.containers, sourceBreaks: fragment.sourceBreaks, structureFragments: fragment.structureFragments,
    }))
    result.noteDecorations ??= []
    result.noteDecorations.push(...fragments)
    return fragments
  }

  measure(kind: DocumentNoteKind, decoration: DocumentNoteDecorationKind, width: number, sectionId: string): LayoutNoteDecoration | undefined {
    const key = `${kind}:${decoration}:${width}:${sectionId}`
    if (this.cache.has(key)) return this.cache.get(key)
    const source = this.content(kind, decoration)
    if (!source) { this.cache.set(key, undefined); return undefined }
    const defaults = documentDefaultStyle(this.model)
    const content = migrateDocumentStoryBlocks(cloneModel(source), [], { kind: 'noteDecoration', noteKind: kind, decoration }, defaults)
    const setup = documentEffectiveSectionSetup(this.model, sectionId)
    const scoped: DocumentModel = { ...this.model, blocks: content.blocks!, sectionSetup: { columnCount: 1, columnGap: 0 },
      sectionHeaderFooters: undefined, footnotes: undefined, endnotes: undefined,
      page: { width, height: setup.page.height, marginTop: 0, marginBottom: 0, marginLeft: 0, marginRight: 0 } }
    const flow = new DocumentSectionFlow(scoped, { paragraphSpacingHost: 'auxiliary', pageFrame: () => ({ index: 0, x: 0, y: 0, width, height: setup.page.height,
      content: { x: 0, y: 0, width, height: Number.POSITIVE_INFINITY }, sectionId, orientation: setup.orientation,
      pageNumber: 1, pageNumberStart: 1, sectionPageIndex: 0, isParityBlank: false, maximumContentHeight: Number.POSITIVE_INFINITY }) })
    const result = createDocumentFlowResult(flow)
    appendDocumentBlocks(scoped.blocks, flow, result, this.measurer, { textDisplay: { ...documentShapeLayoutContext(this.model), combControls: documentFormCombLayoutContext(this.model), ...documentSectionTabDisplay(documentTocLayoutContext(this.model), sectionId) } })
    const measured: LayoutNoteDecoration = { x: 0, y: 0, width, height: Math.max(0, flow.cursor), page: 0, noteKind: kind, kind: decoration,
      lines: result.lines, cells: result.cells, images: result.images, dividers: result.dividers, tableFragments: result.tableFragments ?? [] }
    measured.containers = result.containers; measured.sourceBreaks = result.sourceBreaks; measured.structureFragments = result.structureFragments
    if (!Number.isFinite(measured.height)) throw new RangeError('注释分隔内容产生了无效的排版高度。')
    this.cache.set(key, measured)
    return measured
  }
}

/** Before-page hooks only repeat a separator/notice after actual note content made progress. */
export function documentNoteFlowHasContentOnPage(results: readonly DocumentLayout[], page: number): boolean {
  return results.some(result => [...result.lines, ...result.cells, ...result.images, ...result.dividers, ...(result.tableFragments ?? []),
    ...(result.containers ?? []), ...(result.sourceBreaks ?? []), ...(result.structureFragments ?? [])]
    .some(item => item.page === page))
}

export function translateDocumentNoteDecoration(content: LayoutNoteDecoration, dy: number, bounds: LayoutRect): LayoutNoteDecoration {
  const shifted = translateDocumentNoteContent({ ...content, host: { kind: 'noteDecoration', noteKind: content.noteKind, decoration: content.kind },
    sourceHost: { kind: 'noteDecoration', noteKind: content.noteKind, decoration: content.kind } }, dy, bounds)
  return { ...content, y: shifted.y, lines: shifted.lines, cells: shifted.cells, images: shifted.images,
    dividers: shifted.dividers, tableFragments: shifted.tableFragments, containers: shifted.containers,
    sourceBreaks: shifted.sourceBreaks, structureFragments: shifted.structureFragments }
}

export function positionDocumentNoteDecoration(source: LayoutNoteDecoration, page: LayoutPage, x: number, y: number): LayoutNoteDecoration {
  const clip = { ...page.content }
  const host: DocumentAuxiliaryBlockHost = { kind: 'noteDecoration', noteKind: source.noteKind, decoration: source.kind }
  const rect = <T extends LayoutRect & { clip?: LayoutRect }>(item: T): T => ({ ...translateTableRect(item, x, y),
    host: { ...host }, sectionId: page.sectionId,
    clip: item.clip ? intersectTableRect(translateTableRect(item.clip, x, y), clip) : { ...clip } })
  return { ...source, x, y, page: page.index, lines: source.lines.map(line => ({ ...translateTableLine(line, x, y), page: page.index,
    host: { ...host }, sectionId: page.sectionId,
    clip: line.clip ? intersectTableRect(translateTableRect(line.clip, x, y), clip) : { ...clip } })),
    cells: source.cells.map(item => ({ ...rect(item), page: page.index })), images: source.images.map(item => ({ ...rect(item), page: page.index })),
    dividers: source.dividers.map(item => ({ ...rect(item), page: page.index })), tableFragments: source.tableFragments.map(item => ({ ...rect(item),
      page: page.index, rows: item.rows.map(row => ({ ...row, y: row.y + y })) })),
    containers: source.containers?.map(item => ({ ...rect(item), page: page.index })),
    sourceBreaks: source.sourceBreaks?.map(item => ({ ...rect(item), page: page.index })),
    structureFragments: source.structureFragments?.map(item => ({ ...rect(item), page: page.index })) }
}

/** One fragment per physical column keeps input and table geometry in its actual block host. */
export function documentFlowContentFragments(result: DocumentLayout, flow: DocumentSectionFlow, host: DocumentAuxiliaryBlockHost,
  sectionId: string, sourceHost = host): LayoutAuxiliaryContent[] {
  const groups = new Map<string, { page: number; column: number; fragment?: number }>()
  for (const item of [...result.lines, ...result.cells, ...result.images, ...result.dividers, ...(result.tableFragments ?? []),
    ...(result.containers ?? []), ...(result.sourceBreaks ?? []), ...(result.structureFragments ?? [])]) {
    const column = item.column ?? 0
    groups.set(`${item.page}:${item.sectionFragment}:${column}`, { page: item.page, column, fragment: item.sectionFragment })
  }
  // A later continuous section restarts column numbering on the same sheet.
  const byPage = new Map(flow.pages.map(page => [page.index, page]))
  const position = (entry: { page: number; fragment?: number }) =>
    byPage.get(entry.page)!.sections.findIndex(section => section.fragment === entry.fragment)
  const entries = [...groups.values()].sort((a, b) => a.page - b.page || position(a) - position(b) || a.column - b.column)
  return entries.map(({ page: index, column: columnIndex, fragment }, order) => {
    const page = byPage.get(index)!
    const column = (page.sections.find(section => section.fragment === fragment)?.columns ?? page.sections[0]!.columns).find(column => column.index === columnIndex)!
    const belongs = (item: { page: number; column?: number; sectionFragment?: number }) => item.page === index && (item.column ?? 0) === columnIndex && item.sectionFragment === fragment
    const lines = result.lines.filter(belongs), cells = result.cells.filter(belongs), images = result.images.filter(belongs), dividers = result.dividers.filter(belongs)
    const tableFragments = (result.tableFragments ?? []).filter(belongs)
    const containers = result.containers?.filter(belongs), sourceBreaks = result.sourceBreaks?.filter(belongs), structureFragments = result.structureFragments?.filter(belongs)
    const labels = [...images, ...dividers, ...(sourceBreaks ?? [])].flatMap(item =>
      item.noteBodyLabel ? documentNoteBlockLabels(item).map(label => label.glyph) : [])
    const all = [...lines, ...cells, ...images, ...dividers, ...labels, ...tableFragments, ...(containers ?? []), ...(sourceBreaks ?? []), ...(structureFragments ?? [])],
      top = Math.min(...all.map(item => item.y)), bottom = Math.max(...all.map(item => item.y + item.height))
    const clip = { x: column.x, y: column.y, width: column.width, height: column.height }
    const tagged = <T extends LayoutRect & { clip?: LayoutRect }>(item: T) => ({ ...item, host: { ...host }, sectionId,
      clip: item.clip ? intersectTableRect(item.clip, clip) : { ...clip } })
    return { x: column.x, y: top, width: column.width, height: Math.max(1, bottom - top), page: index, host: { ...host }, sourceHost: { ...sourceHost },
      continuedBefore: order > 0, continuedAfter: order < entries.length - 1, columns: [{ ...column }], lines: lines.map(tagged), cells: cells.map(tagged),
      images: images.map(tagged), dividers: dividers.map(tagged), tableFragments: tableFragments.map(tagged),
      containers: containers?.map(tagged), sourceBreaks: sourceBreaks?.map(tagged), structureFragments: structureFragments?.map(tagged) }
  })
}

/** Ordinary notes reuse the same host geometry as explicit independent inspection pages. */
export function documentNoteContentFragments(result: DocumentLayout, flow: DocumentSectionFlow, label: DocumentNoteLabel,
  sectionId = label.reference.sectionId): LayoutAuxiliaryContent[] {
  return documentFlowContentFragments(result, flow,
    { kind: 'note', noteKind: label.reference.kind, noteId: label.reference.note.id }, sectionId)
}

export function translateDocumentNoteContent(content: LayoutAuxiliaryContent, dy: number, bounds?: LayoutRect): LayoutAuxiliaryContent {
  const shifted = <T extends LayoutRect & { clip?: LayoutRect }>(item: T): T => ({ ...translateTableRect(item, 0, dy),
    ...(item.clip || bounds ? { clip: bounds ? item.clip ? intersectTableRect(translateTableRect(item.clip, 0, dy), bounds) : { ...bounds }
      : translateTableRect(item.clip!, 0, dy) } : {}) })
  return { ...content, y: content.y + dy, columns: content.columns?.map(column => shifted(column)),
    lines: content.lines.map(line => { const translated = translateTableLine(line, 0, dy); return { ...translated,
      ...(bounds ? { clip: translated.clip ? intersectTableRect(translated.clip, bounds) : { ...bounds } } : {}) } }), cells: content.cells.map(shifted), images: content.images.map(shifted),
    dividers: content.dividers.map(shifted), tableFragments: content.tableFragments.map(table => ({ ...shifted(table), rows: table.rows.map(row => ({ ...row, y: row.y + dy })) })),
    containers: content.containers?.map(shifted), sourceBreaks: content.sourceBreaks?.map(shifted), structureFragments: content.structureFragments?.map(shifted) }
}

/** Repeated table headers do not allocate a second note or restart its numbering. */
export function documentLayoutReferencePages(layout: DocumentLayout): Map<string, number> {
  const result = new Map<string, number>()
  const lines = [...layout.lines, ...(layout.auxiliaryContent ?? []).flatMap(content => content.lines),
    ...layout.pageHeaderFooters.flatMap(page => [...page.headerLayoutLines, ...page.footerLayoutLines].map(line => ({ ...line, page: page.page })))].sort((a, b) => a.page - b.page)
  for (const line of lines) {
    if ('repeatedHeader' in line && line.repeatedHeader) continue
    for (const glyph of line.glyphs) if (glyph.note?.role === 'reference') {
      const key = `${glyph.note.noteKind}:${glyph.note.noteId}`
      if (!result.has(key)) result.set(key, line.page)
    }
  }
  return result
}
