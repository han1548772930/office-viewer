import type { DocumentModel, DocumentParagraphStyle, DocumentSectionBreakType } from '../../../domain/model'
import { documentParagraphPagination, documentUsesTraditionalPagination } from '../model/document-paragraph-pagination'
import { documentEffectiveSectionSetup, type EffectiveDocumentSectionSetup } from '../services/document-settings'
import { DEFAULT_DOCUMENT_SECTION_ID, documentSectionIds, resolveSectionHeaderFooter } from '../services/section-header-footer'
import { PAGE_GAP, PAGE_INSET, type LayoutColumn, type LayoutFlowLocation, type LayoutPage, type LayoutSection } from './document-layout-types'
import { documentImageWrapBands, type DocumentImageObstacle } from './document-image-layout'
import { documentSectionColumns, type DocumentSectionColumn } from '../model/document-section-columns'
import { documentCompatibilityMode } from '../model/document-compatibility'
import { documentKeepContentRequirement } from './document-pagination-rules'
import type { DocumentFootnoteSectionCapacity, DocumentFootnoteColumnReservations } from './document-note-footprint'
import { DOCUMENT_PHYSICAL_FRAME_LIMIT } from './document-frame-replay'
import type { DocumentFloatingTablePlacement, DocumentFloatingTablePlacements } from './document-floating-table'

const EPSILON = 1e-6
const equal = (left: number, right: number) => Math.abs(left - right) < EPSILON

export interface DocumentFlowPageFrame extends Pick<LayoutPage, 'index' | 'x' | 'y' | 'width' | 'height' | 'content' | 'orientation' | 'sectionId' | 'pageNumber' | 'pageNumberStart' | 'sectionPageIndex' | 'isParityBlank'> {
  /** A partial first note column can defer an indivisible object to a full continuation page. */
  maximumContentHeight?: number
  columnCount?: number; columnGap?: number
  columnProperties?: DocumentSectionColumn[]
  /** Derived caps for unequal physical columns; source column widths remain unchanged. */
  columnHeights?: readonly number[]
  columnTopOffsets?: readonly number[]
  maximumColumnContentHeights?: readonly number[]
  /** A trial can narrow section capacity while retaining physical page/margin anchors. */
  sectionFrame?: { x: number; y: number; width: number; height: number }
  /** Internal prepared-note mode, retained with geometry for pure/actual replay. */
  noteStory?: boolean
}

export interface DocumentSectionFlowOptions {
  /** Internal replay starts at the real owner, without replaying earlier pages. */
  initialSectionId?: string
  reservedPageBottom?: ReadonlyMap<number, number>
  reservedColumnBottom?: DocumentFootnoteColumnReservations
  footnoteSectionCapacity?: ReadonlyMap<number, DocumentFootnoteSectionCapacity>
  splitContinuousFootnotes?: ReadonlySet<string>
  pageFrame?: (localIndex: number) => DocumentFlowPageFrame
  /** Pure counterpart: may compute geometry but must not allocate external pages or advance a host. */
  previewPageFrame?: (localIndex: number) => DocumentFlowPageFrame | undefined
  /** A private sequential preview cursor; advancing it must not commit the live host. */
  previewPageFrameSequence?: () => (localIndex: number) => DocumentFlowPageFrame | undefined
  referencePageFloors?: ReadonlyMap<string, number>
  beforePageOverflow?: (flow: DocumentSectionFlow) => void
  onPageStart?: (flow: DocumentSectionFlow) => void
  beforeColumnOverflow?: (flow: DocumentSectionFlow) => void
  onColumnStart?: (flow: DocumentSectionFlow) => void
  previewNextFrame?: DocumentFlowTransitionPreview
  /** Explicit managed hook rollback; unknown external hooks are never replayed. */
  checkpoint?: (scope?: DocumentFlowCheckpointScope) => (() => void) | undefined
  /** Reconnect an already allocated frame to a managed parent after rollback. */
  replayPageFrame?: (localIndex: number) => DocumentFlowPageFrame
  /** Auxiliary stories have their own paragraph-top semantics. */
  paragraphSpacingHost?: 'document' | 'auxiliary'
  floatingTableIds?: ReadonlySet<string>
  floatingTablePredictions?: DocumentFloatingTablePlacements
  /** A pure preview can read already placed and provisional body floats on later pages. */
  tableWrapForPage?: (page: LayoutPage) => readonly DocumentImageObstacle[]
}

/** Provider objects can be reused and mutated by their parent. Snapshot all
 * geometry that influences a child layout before comparing replay results. */
function retainFrame(frame: DocumentFlowPageFrame): DocumentFlowPageFrame {
  return { index: frame.index, x: frame.x, y: frame.y, width: frame.width, height: frame.height, content: { ...frame.content },
    orientation: frame.orientation, sectionId: frame.sectionId, pageNumber: frame.pageNumber, pageNumberStart: frame.pageNumberStart,
    sectionPageIndex: frame.sectionPageIndex, isParityBlank: frame.isParityBlank, maximumContentHeight: frame.maximumContentHeight,
    columnCount: frame.columnCount, columnGap: frame.columnGap, columnProperties: frame.columnProperties?.map(column => ({ ...column })),
    columnHeights: frame.columnHeights && [...frame.columnHeights], maximumColumnContentHeights: frame.maximumColumnContentHeights && [...frame.maximumColumnContentHeights],
    columnTopOffsets: frame.columnTopOffsets && [...frame.columnTopOffsets],
    sectionFrame: frame.sectionFrame && { ...frame.sectionFrame }, noteStory: frame.noteStory }
}

export interface DocumentParagraphFlowStart { column: LayoutColumn }

export interface DocumentParagraphDestinationFrame {
  page: LayoutPage
  column: LayoutColumn
  location: LayoutFlowLocation
  fullContentHeight: number
  /** Start after any already scheduled page decoration, while column geometry remains physical. */
  cursor: number
  obstacles: readonly DocumentImageObstacle[]
  /** Continues only a private story preview. Re-measure the same source row
   * after each advance; a changed width can change its actual height. */
  advanceForOpening?: (height: number) => DocumentParagraphDestinationFrame | undefined
  advanceForRequirement?: (requirement: DocumentParagraphDestinationRequirement) => DocumentParagraphDestinationFrame | undefined
  /** Place a speculative source fragment, then replay the real transition.
   * Each candidate has an independent cursor and decoration state. */
  nextAfterContent?: (height: number) => DocumentParagraphDestinationFrame | undefined
}

export interface DocumentParagraphDestinationRequirement {
  height: number
  referenceFloor?: number
  keepTogether?: boolean
}

export interface DocumentParagraphTailRequirement { height: number; referenceFloor: number }

export interface DocumentParagraphPreviewReplay extends Pick<DocumentSectionFlowOptions, 'beforePageOverflow' | 'onPageStart' | 'beforeColumnOverflow' | 'onColumnStart'> {
  markContent?: (page: number, column: number) => void
  auxiliary?: Pick<DocumentAuxiliaryFlowSegment, 'prefixHeight' | 'reservedBottom'>
}

export class DocumentColumnBalanceOverflow extends Error {}
export class DocumentFlowPreviewUnavailable extends Error {}

export interface DocumentFlowCheckpoint {
  restore: () => void
  discoveredFrames: () => boolean
  encounteredUnknown: () => boolean
  frameVersion: () => number
}
export interface DocumentFlowCheckpointScope { allPages?: boolean }

export interface DocumentFlowTransitionRequest { cursor?: number; afterContent?: boolean }
export type DocumentFlowTransitionPreview = (flow: DocumentSectionFlow, request: DocumentFlowTransitionRequest) => DocumentParagraphDestinationFrame | undefined

export interface DocumentAuxiliaryFlowSegment extends Pick<DocumentSectionFlowOptions, 'beforePageOverflow' | 'onPageStart' | 'beforeColumnOverflow' | 'onColumnStart'> {
  useSectionColumns?: boolean
  reservedBottom?: (page: LayoutPage) => number
  prefixHeight?: (page: LayoutPage) => number
  /** Undefined means this destination requires stateful decoration pagination. */
  previewPrefixHeight?: (page: LayoutPage) => number | undefined
  previewNextFrame?: DocumentFlowTransitionPreview
  checkpoint?: () => (() => void) | undefined
}

/** Stateful layout cursor; all state belongs to the derived layout, never the document. */
export class DocumentSectionFlow {
  readonly settings: Map<string, EffectiveDocumentSectionSetup>
  readonly pages: LayoutPage[] = []
  page!: LayoutPage
  section!: LayoutSection
  column!: LayoutColumn
  cursor = 0
  private config: EffectiveDocumentSectionSetup
  private logicalPageNumber: number
  private numberingStart: number
  private fragment = 0
  private boundary: 'page' | 'section' | undefined
  private columnStartReason: 'initial' | 'overflow-page' | 'overflow-column' | 'explicit' | 'paragraph-break' | 'section' = 'initial'
  private readonly firstSectionPages = new Map<string, number>()
  private readonly oddEvenSections: Set<string>
  private readonly populatedPages = new Set<number>()
  private readonly populatedColumns = new Set<LayoutColumn>()
  private readonly maximumHeights = new Map<number, number>()
  private readonly frameColumns = new Map<number, { count: number; gap: number; columns?: DocumentSectionColumn[];
    heights?: readonly number[]; maximumHeights?: readonly number[]; topOffsets?: readonly number[] }>()
  private readonly sectionFrames = new Map<number, { x: number; y: number; width: number; height: number }>()
  private auxiliarySegment?: DocumentAuxiliaryFlowSegment
  private readonly columnInsets: Array<{ left: number; right: number }> = []
  private readonly columnBases = new Map<LayoutColumn, { x: number; width: number }>()
  private readonly imageObstacles = new Map<number, DocumentImageObstacle[]>()
  private readonly imageObstacleOwners = new WeakMap<DocumentImageObstacle, string>()
  private readonly floatingTablePlacements = new Map<number, DocumentFloatingTablePlacement[]>()
  private readonly finishedFloatingTables = new Set<string>()
  private readonly lastTablePlacement = new Map<string, DocumentFloatingTablePlacement>()
  private readonly committedFrames = new Map<number, { frame: DocumentFlowPageFrame; sectionId: string; number: number; blank: boolean }>()
  private frameDiscovery = 0
  private unknownPreviews = 0
  private replayingFrames = false

  private readonly model: DocumentModel;
  private readonly options: DocumentSectionFlowOptions;
  constructor(model: DocumentModel, options: DocumentSectionFlowOptions = {}) {
    this.model = model; this.options = options;

    const ids = documentSectionIds(model)
    this.settings = new Map(ids.map(id => [id, documentEffectiveSectionSetup(model, id)]))
    this.oddEvenSections = new Set(ids.filter(id => resolveSectionHeaderFooter(model, id).differentOddEven))
    this.config = this.settings.get(options.initialSectionId ?? DEFAULT_DOCUMENT_SECTION_ID)!
    if (!this.config) throw new RangeError('均衡重排的原始节不存在。')
    this.numberingStart = this.config.pageNumberStart ?? 1
    this.logicalPageNumber = this.numberingStart
    this.firstSectionPages.set(this.config.sectionId, 0)
    this.activatePage(this.appendPage(this.logicalPageNumber, false))
    this.firstSectionPages.set(this.config.sectionId, this.page.index)
  }

  get location(): LayoutFlowLocation {
    return { sectionId: this.config.sectionId, sectionFragment: this.section.fragment, column: this.column.index }
  }

  get paginationEnabled(): boolean { return documentUsesTraditionalPagination(this.model) }
  get compatibilityMode(): number { return documentCompatibilityMode(this.model) }
  get defaultParagraphKeepLines(): boolean { return documentParagraphPagination({}, this.model).keepLines }
  get currentWrapObstacles(): readonly DocumentImageObstacle[] { return this.wrapObstacles(this.page) }
  get hasWrapObstacles(): boolean { return this.wrapObstacles(this.page).length > 0 }
  get canDiscoverProviderFrames(): boolean { return this.options.pageFrame !== undefined }
  get noteStoryFrame(): boolean { return this.committedFrames.get(this.pages.length - 1)?.frame.noteStory === true }
  addImageObstacle(obstacle: DocumentImageObstacle, ownerId?: string): void {
    this.addObstacleOnPage(this.page.index, obstacle, ownerId)
  }
  private addObstacleOnPage(page: number, obstacle: DocumentImageObstacle, ownerId?: string): void {
    if (ownerId !== undefined) this.imageObstacleOwners.set(obstacle, ownerId)
    const items = this.imageObstacles.get(page) ?? []
    items.push(obstacle); this.imageObstacles.set(page, items)
  }
  removeImageObstacle(obstacle: DocumentImageObstacle, page: number): void {
    const items = this.imageObstacles.get(page)
    if (!items) return
    const index = items.indexOf(obstacle)
    if (index >= 0) items.splice(index, 1)
    if (!items.length) this.imageObstacles.delete(page)
  }
  tableWrapObstacles(): readonly DocumentImageObstacle[] {
    return this.imageObstacles.get(this.page.index) ?? []
  }
  deferFloatingTable(tableId: string): DocumentFlowCheckpoint | undefined {
    if (!this.options.floatingTableIds?.has(tableId)) return
    this.finishedFloatingTables.add(tableId)
    return this.checkpoint()
  }
  placedFloatingTables(): DocumentFloatingTablePlacements { return this.floatingTablePlacements }
  publishFloatingTable(placements: readonly DocumentFloatingTablePlacement[]): void {
    for (const placement of placements) {
      this.rememberFloatingTable(placement)
      this.addObstacleOnPage(placement.page, placement.obstacle, placement.tableId)
      if (placement.page === this.page.index) this.recordFloatingTableHeight(placement)
    }
  }
  private rememberFloatingTable(placement: DocumentFloatingTablePlacement): void {
    const entries = this.floatingTablePlacements.get(placement.page) ?? []
    this.floatingTablePlacements.set(placement.page, [...entries, placement])
    this.rememberLastTablePlacement(placement)
  }
  private rememberLastTablePlacement(placement: DocumentFloatingTablePlacement): void {
    const last = this.lastTablePlacement.get(placement.sectionId)
    if (!last || placement.page > last.page || placement.page === last.page && placement.column > last.column) {
      this.lastTablePlacement.set(placement.sectionId, placement)
    }
  }
  finishPositionedTables(): void {
    const last = this.lastTablePlacement.get(this.config.sectionId)
    if (!last) return
    while (this.page.index < last.page || this.page.index === last.page && this.column.index < last.column) this.nextColumn()
  }
  private recordFloatingTableHeight(placement: DocumentFloatingTablePlacement): void {
    if (placement.sectionId !== this.config.sectionId || placement.sectionFragment !== this.section.fragment) return
    const column = this.section.columns[placement.column]
    if (!column) return
    this.populatedPages.add(this.page.index)
    this.populatedColumns.add(column)
    this.boundary = undefined
    column.usedHeight = Math.max(column.usedHeight, placement.bottom - column.y)
    this.section.usedHeight = Math.max(this.section.usedHeight, column.usedHeight)
  }
  private futureTableWrap(page: LayoutPage): readonly DocumentImageObstacle[] {
    const external = this.options.tableWrapForPage?.(page)
    if (external) return external
    const predictions = this.options.floatingTablePredictions?.get(page.index)
    if (!predictions) return []
    return predictions.filter(placement => !this.finishedFloatingTables.has(placement.tableId)
      && (placement.sectionId === page.sectionId || page.sections.some(section => section.sectionId === placement.sectionId)))
      .map(placement => placement.obstacle)
  }
  private wrapObstacles(page: LayoutPage): readonly DocumentImageObstacle[] {
    const existing = this.imageObstacles.get(page.index) ?? [], future = this.futureTableWrap(page)
    return future.length ? [...existing, ...future] : existing
  }
  recordPositionedTable(obstacle: DocumentImageObstacle, ownerId: string, bottom: number, register: boolean): void {
    this.addImageObstacle(obstacle, ownerId)
    if (register && this.options.floatingTableIds?.has(ownerId)) {
      this.finishedFloatingTables.add(ownerId)
      this.rememberFloatingTable({ ...this.location, page: this.page.index, tableId: ownerId, obstacle, bottom })
    }
    this.populatedPages.add(this.page.index)
    this.populatedColumns.add(this.column)
    this.boundary = undefined
    this.column.usedHeight = Math.max(this.column.usedHeight, bottom - this.column.y)
    this.section.usedHeight = Math.max(...this.section.columns.map(column => column.usedHeight))
  }
  imageWrapBandsAt(y: number, height: number, insetStart = 0, insetEnd = 0,
    additional: readonly DocumentImageObstacle[] = [], column = this.column) {
    const existing = this.wrapObstacles(this.page)
    return documentImageWrapBands({ ...column, x: column.x + insetStart,
      width: Math.max(1, column.width - insetStart - insetEnd) }, y, height, additional.length ? [...existing, ...additional] : existing)
  }
  imageWrapBands(height: number, insetStart = 0, insetEnd = 0, openingSpace?: () => number) {
    for (let attempt = 0; attempt <= this.wrapObstacles(this.page).length + 1; attempt++) {
      const spaceBefore = openingSpace?.() ?? 0
      const page = this.page.index, column = this.column, section = this.section,
        bands = this.imageWrapBandsAt(this.cursor + spaceBefore, height, insetStart, insetEnd)
      const distance = bands[0]!.y - this.cursor - spaceBefore
      if (distance <= 1e-6) return bands
      this.ensureRoom(distance + height + spaceBefore, () => distance + height + (openingSpace?.() ?? 0))
      if (page !== this.page.index || column !== this.column || section !== this.section) continue
      this.consume(distance)
      return bands.map(band => ({ ...band, y: this.cursor + spaceBefore }))
    }
    return [{ x: this.column.x + insetStart, y: this.cursor + (openingSpace?.() ?? 0), width: Math.max(1, this.column.width - insetStart - insetEnd), height }]
  }
  imageWrapBand(height: number, openingSpace?: () => number) {
    return this.imageWrapBands(height, 0, 0, openingSpace).sort((a, b) => b.width - a.width || a.x - b.x)[0]!
  }
  paragraphPagination(style: DocumentParagraphStyle) { return documentParagraphPagination(style, this.model) }
  get remainingContentHeight(): number { return Math.max(0, this.column.y + this.column.height - this.cursor) }
  get atColumnStart(): boolean { return !this.populatedColumns.has(this.column)
    || this.cursor <= this.column.y + (this.auxiliarySegment?.prefixHeight?.(this.page) ?? 0) + EPSILON }
  get atFullColumnStart(): boolean { return this.atColumnStart
    && equal(this.column.height - (this.auxiliarySegment?.prefixHeight?.(this.page) ?? 0), this.fullPageContentHeight) }

  paragraphFlowStart(): DocumentParagraphFlowStart { return { column: this.column } }

  /** Read-only next-frame geometry. Only explicit pure provider/decoration
   * previews run here; committing hooks never run during look-ahead. */
  nextParagraphFrame(request: DocumentFlowTransitionRequest = {}): DocumentParagraphDestinationFrame | undefined {
    const next = this.section.columns[this.column.index + 1]
    const knownColumn = () => next ? { page: this.page, column: { ...next, ...this.insetGeometry(this.columnBases.get(next) ?? next) },
      location: { ...this.location, column: next.index }, fullContentHeight: this.fullColumnContentHeight(this.page, next.index),
      cursor: next.y, obstacles: this.wrapObstacles(this.page) } : undefined
    const auxiliary = this.auxiliarySegment
    const auxiliaryColumnHooks = auxiliary?.beforeColumnOverflow || auxiliary?.onColumnStart
    const unknown = () => {
      const known = this.options.beforeColumnOverflow || this.options.onColumnStart || auxiliaryColumnHooks ? undefined : knownColumn()
      if (!known) this.unknownPreviews++
      return known
    }
    const auxiliaryTransition = this.auxiliarySegment?.previewNextFrame
    if (auxiliaryTransition && (this.options.beforePageOverflow || this.options.onPageStart || this.options.beforeColumnOverflow || this.options.onColumnStart)
      || this.options.previewNextFrame && (auxiliary?.beforePageOverflow || auxiliary?.onPageStart || auxiliaryColumnHooks) && !auxiliaryTransition) return unknown()
    const transition = auxiliaryTransition ?? this.options.previewNextFrame
    if (transition) return transition(this, request) ?? unknown()
    if (this.options.beforePageOverflow || this.options.onPageStart || this.options.beforeColumnOverflow || this.options.onColumnStart || auxiliaryColumnHooks || auxiliary?.beforePageOverflow
      || this.auxiliarySegment?.onPageStart && !this.auxiliarySegment.previewPrefixHeight || this.pages.length >= 40_000) return unknown()
    return this.previewParagraphTransitions(request, () => ({ onPageStart: target => {
      const predict = this.auxiliarySegment?.previewPrefixHeight, predicted = predict?.(target.page)
      if (predict && predicted === undefined) throw new DocumentFlowPreviewUnavailable()
      const prefix = predicted ?? this.auxiliarySegment?.prefixHeight?.(target.page) ?? 0
      if (!Number.isFinite(prefix) || prefix < 0) throw new RangeError('注释页首预览高度必须为非负有限值。')
      target.addSpace(prefix)
    } })) ?? unknown()
  }

  get paragraphDestinationDependsOnCursor(): boolean {
    return !!(this.auxiliarySegment?.previewNextFrame ?? this.options.previewNextFrame)
  }

  currentParagraphFrame(): DocumentParagraphDestinationFrame {
    return { page: this.page, column: { ...this.column }, location: { ...this.location }, cursor: this.cursor,
      fullContentHeight: this.fullPageContentHeight, obstacles: this.wrapObstacles(this.page) }
  }

  /** Roll back only derived append state. Committed provider frames remain
   * available so a newly revealed destination can be reflowed without another
   * external allocation. Every stateful hook must explicitly participate. */
  checkpoint(scope: DocumentFlowCheckpointScope = {}): DocumentFlowCheckpoint | undefined {
    const external = this.options.checkpoint?.(scope), auxiliary = this.auxiliarySegment?.checkpoint?.()
    if ((this.options.beforePageOverflow || this.options.onPageStart || this.options.beforeColumnOverflow || this.options.onColumnStart || this.options.replayPageFrame || this.options.checkpoint) && !external
      || (this.auxiliarySegment?.beforePageOverflow || this.auxiliarySegment?.onPageStart
        || this.auxiliarySegment?.beforeColumnOverflow || this.auxiliarySegment?.onColumnStart) && !auxiliary) return undefined
    const retainedPages = [...this.pages], pages = (scope.allPages ? this.pages : [this.page]).map(page => ({ page,
      value: { ...page, content: { ...page.content }, sections: [...page.sections] } })),
      sections = pages.flatMap(({ page }) => page.sections.map(section => ({ section, value: { ...section, columns: [...section.columns] } }))),
      columns = sections.flatMap(({ section }) => section.columns.map(column => ({ column, value: { ...column } })))
    const state = { page: this.page, section: this.section, column: this.column, cursor: this.cursor, config: this.config,
      logicalPageNumber: this.logicalPageNumber, numberingStart: this.numberingStart, fragment: this.fragment,
      boundary: this.boundary, columnStartReason: this.columnStartReason, auxiliarySegment: this.auxiliarySegment }
    const maps = <K, V>(map: Map<K, V>) => { const values = [...map]; return () => { map.clear(); for (const [key, value] of values) map.set(key, value) } }
    const sets = <T>(set: Set<T>) => { const values = [...set]; return () => { set.clear(); for (const value of values) set.add(value) } }
    const restoreCollections = [maps(this.firstSectionPages), maps(this.maximumHeights), maps(this.frameColumns), maps(this.sectionFrames),
      maps(this.columnBases), sets(this.populatedPages), sets(this.populatedColumns), maps(this.floatingTablePlacements),
      maps(this.lastTablePlacement), sets(this.finishedFloatingTables)]
    const insets = [...this.columnInsets], obstacles = [...this.imageObstacles].map(([page, values]) => [page, [...values]] as const),
      discovered = this.frameDiscovery, unknown = this.unknownPreviews
    const initialFrames = new Map(this.committedFrames)
    const sameFrames = (frames: typeof initialFrames) => frames.size === this.committedFrames.size
      && [...frames].every(([index, entry]) => JSON.stringify(entry.frame) === JSON.stringify(this.committedFrames.get(index)?.frame))
    let observedFrames = initialFrames, observedVersion = discovered
    // Nested column capacity trials can temporarily change a frame and then
    // settle on its original geometry. Only the final retained route can
    // require another source replay; transient trials are not new progress.
    return { discoveredFrames: () => !sameFrames(initialFrames), encounteredUnknown: () => this.unknownPreviews > unknown,
      frameVersion: () => {
        if (!sameFrames(observedFrames)) { observedFrames = new Map(this.committedFrames); observedVersion++ }
        return observedVersion
      },
      restore: () => {
        external?.(); auxiliary?.()
        for (const snapshot of columns) Object.assign(snapshot.column, snapshot.value)
        for (const snapshot of sections) Object.assign(snapshot.section, snapshot.value)
        for (const snapshot of pages) Object.assign(snapshot.page, snapshot.value)
        this.pages.length = 0; this.pages.push(...retainedPages)
        Object.assign(this, state)
        for (const restore of restoreCollections) restore()
        this.columnInsets.length = 0; this.columnInsets.push(...insets)
        this.imageObstacles.clear(); for (const [page, values] of obstacles) this.imageObstacles.set(page, [...values])
        this.replayingFrames = true
      } }
  }

  /** Replay a finite route from the original cursor for every candidate. A
   * rejected cut must never reuse another cut's consumed source or notices. */
  previewParagraphTransitions(request: DocumentFlowTransitionRequest,
    createReplay: () => DocumentParagraphPreviewReplay): DocumentParagraphDestinationFrame | undefined {
    const build = (route: readonly number[]): DocumentParagraphDestinationFrame | undefined => {
      if (route.length >= DOCUMENT_PHYSICAL_FRAME_LIMIT) { this.unknownPreviews++; return undefined }
      const replay = createReplay()
      if (request.afterContent) replay.markContent?.(this.page.index, this.column.index)
      try {
        const branch = this.createPreviewBranch(request.cursor ?? this.cursor, replay)
        const advance = (height = 0) => {
          if (height > 0) { branch.consume(height); replay.markContent?.(branch.page.index, branch.column.index) }
          branch.nextColumn()
          while (branch.remainingContentHeight <= EPSILON) branch.nextColumn()
        }
        advance()
        for (const height of route) advance(height)
        const frame = branch.currentParagraphFrame(), room = branch.remainingContentHeight,
          oversizedThreshold = branch.oversizedRowThreshold, atFullStart = branch.atFullColumnStart
        const successors = new Map<number, DocumentParagraphDestinationFrame | undefined>()
        const successor = (height: number) => {
          if (!successors.has(height)) successors.set(height, build([...route, height]))
          return successors.get(height)
        }
        frame.advanceForRequirement = ({ height, referenceFloor = 0, keepTogether = false }) => {
          if (!Number.isFinite(height) || height <= 0) throw new RangeError('目的帧首行占高必须为正的有限值。')
          if (!Number.isSafeInteger(referenceFloor) || referenceFloor < 0) throw new RangeError('目的帧引用页下限必须为非负安全整数。')
          const required = keepTogether ? documentKeepContentRequirement(height, frame.fullContentHeight, room, atFullStart) : height
          return referenceFloor <= frame.page.index && (required === undefined || required <= room + EPSILON
            || oversizedThreshold !== undefined && required > oversizedThreshold) ? frame : successor(0)
        }
        frame.advanceForOpening = height => frame.advanceForRequirement!({ height })
        frame.nextAfterContent = height => {
          if (!Number.isFinite(height) || height < 0) throw new RangeError('目的帧内容占高必须为非负的有限值。')
          if (height > room + EPSILON && !(oversizedThreshold !== undefined && height > oversizedThreshold)) return undefined
          return successor(height)
        }
        // Geometry snapshots remain serializable/comparable. Continuations
        // are private capabilities, not part of their observable DTO fields.
        for (const key of ['advanceForRequirement', 'advanceForOpening', 'nextAfterContent'])
          Object.defineProperty(frame, key, { enumerable: false })
        return frame
      } catch (error) {
        if (error instanceof DocumentFlowPreviewUnavailable) { this.unknownPreviews++; return undefined }
        throw error
      }
    }
    return build([])
  }

  /** Speculative decoration layout has its own page sequence and state. Only
   * pure providers are reachable, within the document's physical frame budget. */
  createPreviewBranch(cursor: number, hooks: DocumentParagraphPreviewReplay): DocumentSectionFlow {
    if (!Number.isFinite(cursor) || cursor < this.cursor - EPSILON || cursor > this.column.y + this.column.height + EPSILON) {
      throw new DocumentFlowPreviewUnavailable()
    }
    const source = this, origin = this.pages.length - 1, page = this.page, section = this.section
    const preview = this.options.previewPageFrameSequence?.() ?? this.options.previewPageFrame
    const columnBases = section.columns.map(column => this.columnBases.get(column) ?? column)
    const properties = columnBases.map((base, index) => ({ width: base.width,
      paddingEnd: index + 1 < columnBases.length ? Math.max(0, columnBases[index + 1]!.x - base.x - base.width) : 0 }))
    let previous = page
    const branch = new DocumentSectionFlow(this.model, { ...hooks, initialSectionId: this.config.sectionId,
      reservedPageBottom: this.options.reservedPageBottom, reservedColumnBottom: this.options.reservedColumnBottom, referencePageFloors: this.options.referencePageFloors,
      paragraphSpacingHost: this.options.paragraphSpacingHost,
      tableWrapForPage: target => target.index === page.index ? source.futureTableWrap(target) : source.wrapObstacles(target),
      pageFrame: local => {
        if (origin + local >= DOCUMENT_PHYSICAL_FRAME_LIMIT) throw new DocumentFlowPreviewUnavailable()
        if (!local) return { ...page, content: { ...page.content }, columnProperties: properties,
          columnHeights: section.columns.map(column => column.height),
          columnTopOffsets: section.columns.map(column => column.y - section.y),
          maximumColumnContentHeights: section.columns.map(column => source.fullColumnContentHeight(page, column.index)),
          sectionFrame: { x: section.x, y: section.y, width: section.width,
            height: section.height + source.pageReservation(page) + (source.auxiliarySegment?.reservedBottom?.(page) ?? 0) },
          maximumContentHeight: source.pageContentCapacity(page), noteStory: source.noteStoryFrame }
        const retained = source.committedFrames.get(origin + local)
        const known = retained?.sectionId === source.config.sectionId ? retained.frame : undefined
        // Stateful pure sequences must observe retained predecessors too
        // (for example a note mode that stays active after a narrow frame).
        const predicted = source.options.pageFrame ? preview?.(origin + local) : undefined
        const frame = source.options.pageFrame ? known ?? predicted
          : source.pageGeometry(source.logicalPageNumber + local, false, undefined, { index: origin + local, previous })
        if (!frame) throw new DocumentFlowPreviewUnavailable()
        previous = { ...frame, sections: [] }
        return frame
      },
    })
    branch.config = { ...this.config }
    branch.logicalPageNumber = this.logicalPageNumber; branch.numberingStart = this.numberingStart
    branch.fragment = this.fragment; branch.section.fragment = section.fragment; branch.section.columnSeparator = section.columnSeparator
    branch.section.height = section.height
    branch.firstSectionPages.clear(); for (const [id, first] of this.firstSectionPages) branch.firstSectionPages.set(id, first)
    if (hooks.auxiliary) branch.auxiliarySegment = hooks.auxiliary
    else if (this.auxiliarySegment) branch.auxiliarySegment = { useSectionColumns: this.auxiliarySegment.useSectionColumns, prefixHeight: page => {
      const predict = this.auxiliarySegment?.previewPrefixHeight, height = predict?.(page)
      if (predict && height === undefined) throw new DocumentFlowPreviewUnavailable()
      return height ?? this.auxiliarySegment?.prefixHeight?.(page) ?? 0
    }, reservedBottom: this.auxiliarySegment.reservedBottom }
    section.columns.forEach((column, index) => {
      const target = branch.section.columns[index]!
      target.height = column.height; target.usedHeight = column.usedHeight; target.full = column.full
      if (this.populatedColumns.has(column)) branch.populatedColumns.add(target)
    })
    branch.column = branch.section.columns[this.column.index]!
    branch.columnInsets.push(...this.columnInsets.map(inset => ({ ...inset })))
    if (branch.columnInsets.length) branch.applyColumnInsets(branch.column)
    branch.cursor = cursor; branch.recordHeight()
    if (cursor > branch.column.y + EPSILON) branch.populatedColumns.add(branch.column)
    branch.columnStartReason = this.columnStartReason; branch.boundary = this.boundary
    if (this.populatedPages.has(page.index) || cursor > this.cursor + EPSILON) branch.populatedPages.add(page.index)
    for (const obstacle of this.imageObstacles.get(page.index) ?? []) branch.addImageObstacle({ ...obstacle }, this.imageObstacleOwners.get(obstacle))
    return branch
  }

  /** Committed pages are reusable. Future ordinary pages or one explicit pure
   * custom successor are geometry only; publishing still requires append. */
  previewPhysicalPage(index: number): LayoutPage | undefined {
    if (!Number.isSafeInteger(index) || index < 0 || index >= 40_000) throw new RangeError('页面预览索引超出物理页预算。')
    if (index < this.pages.length) return this.pages[index]
    if (this.options.beforePageOverflow || this.options.onPageStart || this.options.beforeColumnOverflow || this.options.onColumnStart || this.auxiliarySegment) return undefined
    const retained = this.committedFrames.get(index)
    if (retained?.sectionId === this.config.sectionId) return this.pageGeometry(retained.number, retained.blank, retained.frame)
    if (this.options.pageFrame) {
      if (index !== this.pages.length) return undefined
      const frame = this.options.previewPageFrame?.(index)
      return frame && this.pageGeometry(this.logicalPageNumber + 1, false, frame)
    }
    let previous = this.pages.at(-1)
    for (let next = this.pages.length; next <= index; next++) previous = this.pageGeometry(
      this.logicalPageNumber + next - this.pages.length + 1, false, undefined, { index: next, previous })
    return previous
  }

  /** A pure provider may describe successive virtual pages. Unknown hooks or
   * a missing frame stop only this private sequence, never the real layout. */
  physicalPagePreviewSequence(): (index: number) => LayoutPage | undefined {
    const pages = [...this.pages], origin = pages.length, source = this
    const preview = this.options.previewPageFrameSequence?.() ?? this.options.previewPageFrame
    return index => {
      if (!Number.isSafeInteger(index) || index < 0 || index >= 40_000) throw new RangeError('页面预览索引超出物理页预算。')
      if (index < pages.length) return pages[index]
      if (source.options.beforePageOverflow || source.options.onPageStart || source.options.beforeColumnOverflow || source.options.onColumnStart || source.auxiliarySegment) return undefined
      while (pages.length <= index) {
        if (pages.length >= DOCUMENT_PHYSICAL_FRAME_LIMIT) return undefined
        const local = pages.length, retained = source.committedFrames.get(local), predicted = preview?.(local),
          frame = retained?.sectionId === source.config.sectionId ? retained.frame : predicted
        if (source.options.pageFrame && !frame) return undefined
        pages.push(source.pageGeometry(source.logicalPageNumber + local - origin + 1, false, frame, { index: local, previous: pages.at(-1) }))
      }
      return pages[index]
    }
  }

  /** Suppression changes only derived placement. A paragraph pushed into an
   * empty frame differs from one beginning after an author break token. */
  paragraphSpaceBefore(height: number, start: DocumentParagraphFlowStart, previousParagraph: boolean, pageBreakBefore = false,
    destination?: DocumentParagraphDestinationFrame): number {
    if (!this.paginationEnabled || !destination && !this.atColumnStart || this.auxiliarySegment
      || (this.options.paragraphSpacingHost ?? (this.model.metadata?.documentEditingBlockHost ? 'auxiliary' : 'document')) === 'auxiliary') return height
    const column = destination?.column ?? this.column, page = destination?.page ?? this.page
    const reason = destination ? page.index === this.page.index ? 'overflow-column' : 'overflow-page' : this.columnStartReason
    if (pageBreakBefore && this.compatibilityMode <= 14
      && (start.column !== column || reason === 'paragraph-break')) return height
    if (start.column === column) {
      return reason === 'paragraph-break' || reason === 'overflow-page' && previousParagraph ? 0 : height
    }
    // The SDK preserves a moved opening on the starting page of a later
    // section. First-section and subsequent-page overflow suppress it.
    return this.config.sectionId !== documentSectionIds(this.model)[0]
      && this.firstSectionPages.get(this.config.sectionId) === page.index ? height : 0
  }

  /** Author pageBreakBefore starts a physical page and reuses an existing blank
   * boundary, unlike two distinct explicit break tokens in the content stream. */
  paragraphPageBreakBefore(): void {
    if (this.paginationEnabled && this.populatedPages.has(this.page.index)) this.newPage('paragraph')
  }

  /** A fitting group moves as a unit. An oversized paragraph starts on a full
   * column, then its line layout is allowed to make finite progress. */
  keepContentTogether(height: number, afterAdvance?: () => number): void {
    if (!this.paginationEnabled || !Number.isFinite(height) || height <= 0) return
    // Leading host padding cannot be fixed by skipping one more equally sized
    // empty page. Relax the keep rule there and let whole lines split.
    const required = documentKeepContentRequirement(height, this.fullPageContentHeight, this.remainingContentHeight, this.atFullColumnStart)
    if (required !== undefined) this.ensureRoom(required, height <= this.fullPageContentHeight + EPSILON ? afterAdvance
      : afterAdvance && (() => Math.min(Math.max(1, afterAdvance()), this.fullPageContentHeight)))
  }

  /** Decorated containers narrow the same pagination cursor, including continuation columns. */
  withColumnInsets(left: number, right: number, work: () => void): void {
    if (![left, right].every(value => Number.isFinite(value) && value >= 0)) throw new RangeError('容器内边距无效。')
    this.columnInsets.push({ left, right }); this.applyColumnInsets(this.column)
    try { work() } finally {
      this.columnInsets.pop()
      for (const column of this.columnBases.keys()) this.applyColumnInsets(column)
      if (!this.columnInsets.length) this.columnBases.clear()
    }
  }

  /** Independent column contents share parent physical frames, rather than creating document pages. */
  fork(pageFrame: NonNullable<DocumentSectionFlowOptions['pageFrame']>, previewPageFrame?: DocumentSectionFlowOptions['previewPageFrame'],
    options: Pick<DocumentSectionFlowOptions, 'beforePageOverflow' | 'previewNextFrame' | 'checkpoint' | 'replayPageFrame'> = {}): DocumentSectionFlow {
    const child = new DocumentSectionFlow(this.model, { pageFrame, previewPageFrame, initialSectionId: this.config.sectionId, referencePageFloors: this.options.referencePageFloors,
      paragraphSpacingHost: this.options.paragraphSpacingHost, ...options })
    for (const [id, firstPage] of this.firstSectionPages) child.firstSectionPages.set(id, firstPage)
    return child
  }

  /** Replay uses the ordinary layout engine. Keeps still see the real physical
   * capacity, while only this final fragment's usable height is reduced. */
  columnBalanceTrial(height: number, replacedImageOwners: ReadonlySet<string> = new Set()): DocumentSectionFlow {
    if (!Number.isFinite(height) || height <= 0 || height > this.section.height + EPSILON) throw new RangeError('均衡试排高度无效。')
    const section = this.section, page = this.page, fullHeight = this.fullPageContentHeight
    const columns = section.columns.map((column, index) => ({ width: column.width,
      paddingEnd: index + 1 === section.columns.length ? 0 : Math.max(0, section.columns[index + 1]!.x - column.x - column.width) }))
    const trial = new DocumentSectionFlow(this.model, {
      initialSectionId: this.config.sectionId, referencePageFloors: this.options.referencePageFloors,
      paragraphSpacingHost: this.options.paragraphSpacingHost,
      floatingTableIds: this.options.floatingTableIds,
      floatingTablePredictions: this.options.floatingTablePredictions,
      pageFrame: local => {
        if (local > 0) throw new DocumentColumnBalanceOverflow()
        return { ...page, content: { ...page.content }, sectionFrame: { x: section.x, y: section.y, width: section.width, height }, columnProperties: columns,
          columnHeights: section.columns.map(column => Math.min(height, column.height)),
          columnTopOffsets: section.columns.map(column => column.y - section.y),
          maximumColumnContentHeights: section.columns.map(column => this.fullColumnContentHeight(page, column.index)), maximumContentHeight: fullHeight }
      },
      beforePageOverflow: () => { throw new DocumentColumnBalanceOverflow() },
    })
    for (const owner of this.finishedFloatingTables) if (!replacedImageOwners.has(owner)) trial.finishedFloatingTables.add(owner)
    for (const [id, firstPage] of this.firstSectionPages) trial.firstSectionPages.set(id, firstPage)
    for (const obstacle of this.imageObstacles.get(page.index) ?? []) {
      const owner = this.imageObstacleOwners.get(obstacle)
      if (owner === undefined || !replacedImageOwners.has(owner)) trial.addImageObstacle({ ...obstacle }, owner)
    }
    return trial
  }

  /** Commit only completed derived geometry; persistent content is untouched. */
  commitColumnBalance(candidate: LayoutSection, trial?: DocumentSectionFlow, replacedOwners: ReadonlySet<string> = new Set()): void {
    if (candidate.columns.length !== this.section.columns.length || candidate.columns.some((column, index) =>
      !equal(column.width, this.section.columns[index]!.width) || !equal(column.x, this.section.columns[index]!.x))) throw new RangeError('均衡结果不属于当前栏几何。')
    let last = 0
    this.section.columns.forEach((column, index) => {
      column.usedHeight = candidate.columns[index]!.usedHeight; column.full = false
      this.populatedColumns.delete(column)
      if (column.usedHeight > EPSILON) { this.populatedColumns.add(column); last = index }
    })
    this.section.usedHeight = candidate.usedHeight
    this.column = this.section.columns[last]!; this.cursor = this.column.y + this.column.usedHeight
    if (trial) {
      this.imageObstacles.delete(this.page.index)
      for (const obstacle of trial.imageObstacles.get(trial.page.index) ?? []) this.addImageObstacle({ ...obstacle }, trial.imageObstacleOwners.get(obstacle))
      const retained = this.floatingTablePlacements.get(this.page.index)
      if (retained?.some(placement => replacedOwners.has(placement.tableId))) {
        this.floatingTablePlacements.set(this.page.index, retained.filter(placement => !replacedOwners.has(placement.tableId)))
        this.lastTablePlacement.clear()
        for (const placements of this.floatingTablePlacements.values()) for (const placement of placements) this.rememberLastTablePlacement(placement)
        for (const placement of trial.floatingTablePlacements.get(trial.page.index) ?? []) {
          this.rememberFloatingTable({ ...placement, sectionFragment: this.section.fragment })
        }
      }
    }
  }

  private applyColumnInsets(column: LayoutColumn): void {
    if (!this.columnBases.has(column)) this.columnBases.set(column, { x: column.x, width: column.width })
    const base = this.columnBases.get(column)!
    Object.assign(column, this.insetGeometry(base))
  }

  private insetGeometry(base: { x: number; width: number }): { x: number; width: number } {
    let x = base.x, width = base.width
    for (const inset of this.columnInsets) {
      const sum = inset.left + inset.right, scale = sum > width - 1 ? Math.max(0, width - 1) / Math.max(1, sum) : 1
      x += inset.left * scale; width = Math.max(1, width - sum * scale)
    }
    return { x, width }
  }

  get fullPageContentHeight(): number {
    return this.fullColumnContentHeight(this.page, this.column.index)
  }

  private fullColumnContentHeight(page: LayoutPage, column: number): number {
    const columns = this.options.reservedColumnBottom?.get(page.index)
    const maximum = this.independentAuxiliaryColumn ? this.pageContentCapacity(page)
      : this.frameColumns.get(page.index)?.maximumHeights?.[column]
        ?? (columns?.sectionId === this.config.sectionId && columns.heights[column] !== undefined
          ? page.content.height - this.columnReservation(page, column) : this.pageContentCapacity(page))
    // Decoration measurement deliberately uses an infinite probe frame; only
    // physical per-column caps must be finite.
    if (Number.isNaN(maximum) || maximum < 0) throw new RangeError('栏完整内容高度无效。')
    return Math.max(0, maximum - (this.auxiliarySegment?.reservedBottom?.(page) ?? 0)
      - (this.auxiliarySegment?.prefixHeight?.(page) ?? 0))
  }

  /** Capacity after body footnotes, before this auxiliary story's own decorations. */
  pageContentCapacity(page: LayoutPage): number {
    return this.maximumHeights.get(page.index) ?? page.content.height - this.pageReservation(page)
  }

  referencePageFloor(runIds: readonly string[]): number {
    return runIds.reduce((page, id) => Math.max(page, this.options.referencePageFloors?.get(id) ?? 0), 0)
  }

  /** Retain reference boundaries from earlier passes while recomputing their reservations. */
  advanceToPage(index: number): void {
    while (this.page.index < index) this.nextColumn()
  }

  private get independentAuxiliaryColumn(): boolean {
    return !!this.auxiliarySegment && !this.auxiliarySegment.useSectionColumns
  }

  beginAuxiliarySegment(segment: DocumentAuxiliaryFlowSegment): void {
    this.auxiliarySegment = segment
    if (segment.useSectionColumns) {
      // The section-end note starts after occupied content in this column.
      // Floating tables update usedHeight without advancing the body cursor.
      this.cursor = Math.max(this.cursor, this.column.y + this.column.usedHeight)
      return
    }
    const top = this.section.y + this.section.usedHeight
    this.config = { ...this.config, columnCount: 1, columnGap: 0, columns: [{ width: this.page.content.width, paddingEnd: 0 }], columnSeparator: 'none' }
    this.activateSection(this.createSection(this.page, top))
  }

  endAuxiliarySegment(): void {
    const resetColumns = this.independentAuxiliaryColumn
    this.auxiliarySegment = undefined
    if (!resetColumns) return
    const top = this.section.y + this.section.usedHeight
    this.config = this.settings.get(this.config.sectionId)!
    this.activateSection(this.createSection(this.page, top))
  }

  /** Append a real physical page for a note continuation beyond the body. */
  appendAuxiliaryPage(): LayoutPage { this.newPage('overflow'); return this.page }

  /** Release only empty project-owned trailing pages allocated during an
   * auxiliary pass. Original body pages and any occupied frame are retained;
   * external allocations remain cached for subsequent reuse. */
  auxiliaryPageFinalizer(): (usedPages: ReadonlySet<number>) => void {
    const minimum = this.pages.length, original = { page: this.page, section: this.section, column: this.column, cursor: this.cursor,
      fragment: this.fragment, logicalPageNumber: this.logicalPageNumber, numberingStart: this.numberingStart,
      boundary: this.boundary, columnStartReason: this.columnStartReason }
    return usedPages => {
      let removed = false
      while (this.pages.length > minimum) {
        const page = this.pages.at(-1)!
        if (usedPages.has(page.index) || this.populatedPages.has(page.index) || this.imageObstacles.get(page.index)?.length
          || page.sections.some(section => section.usedHeight > EPSILON)) break
        this.pages.pop(); this.maximumHeights.delete(page.index); this.frameColumns.delete(page.index); this.sectionFrames.delete(page.index)
        for (const section of page.sections) for (const column of section.columns) {
          this.columnBases.delete(column); this.populatedColumns.delete(column)
        }
        removed = true
      }
      if (!removed) return
      this.replayingFrames = true
      if (this.pages.length === minimum) { Object.assign(this, original); return }
      this.page = this.pages.at(-1)!; this.section = this.page.sections.at(-1)!; this.column = this.section.columns.at(-1)!
      this.cursor = this.column.y + this.column.usedHeight
      this.fragment = this.section.fragment + 1; this.logicalPageNumber = this.page.pageNumber; this.numberingStart = this.page.pageNumberStart
      this.boundary = undefined; this.columnStartReason = 'overflow-page'
    }
  }

  addSpace(height: number): void {
    this.cursor += height
    this.recordHeight()
  }

  consume(height: number): void {
    this.cursor += height
    this.populatedPages.add(this.page.index)
    this.populatedColumns.add(this.column)
    this.boundary = undefined
    this.recordHeight()
  }

  private recordHeight(): void {
    this.column.usedHeight = Math.max(this.column.usedHeight, this.cursor - this.column.y)
    this.section.usedHeight = Math.max(...this.section.columns.map(column => column.usedHeight))
  }

  /** An oversized indivisible row is placed once on a fresh full-height column. */
  get oversizedRowThreshold(): number | undefined {
    if (this.column.height <= EPSILON) return undefined
    const prefix = this.auxiliarySegment?.prefixHeight?.(this.page) ?? 0
    const topOffset = this.frameColumns.get(this.page.index)?.topOffsets?.[this.column.index] ?? 0
    return this.atColumnStart && equal(this.column.y, this.page.content.y + topOffset)
      && equal(this.column.height - prefix, this.fullPageContentHeight) ? this.column.height - prefix : undefined
  }

  ensureRoom(height: number, afterAdvance?: () => number): void {
    while (this.cursor + height > this.column.y + this.column.height + EPSILON) {
      if (this.column.height <= EPSILON) { this.nextColumn(); height = afterAdvance?.() ?? height; continue }
      const oversizedThreshold = this.oversizedRowThreshold
      if (oversizedThreshold !== undefined && height > oversizedThreshold) return
      this.nextColumn()
      height = afterAdvance?.() ?? height
    }
  }

  nextColumn(explicit = false): void {
    if (explicit) this.section.hasExplicitColumnBreak = true
    this.column.full = true
    const next = this.section.columns[this.column.index + 1]
    if (next) {
      const previous = this.column
      this.auxiliarySegment?.beforeColumnOverflow?.(this)
      if (this.column !== previous) return
      this.options.beforeColumnOverflow?.(this)
      if (this.column !== previous) return
      this.column = next; if (this.columnInsets.length) this.applyColumnInsets(next); this.cursor = next.y
      this.columnStartReason = explicit ? 'explicit' : 'overflow-column'
      this.auxiliarySegment?.onColumnStart?.(this)
      this.options.onColumnStart?.(this)
      return
    }
    const previousPage = this.page
    this.auxiliarySegment?.beforePageOverflow?.(this)
    if (this.page !== previousPage) return
    this.options.beforePageOverflow?.(this)
    if (this.page !== previousPage) return
    this.newPage('overflow')
    if (explicit) this.columnStartReason = 'explicit'
  }

  pageBreak(): void {
    // A rendered page boundary at the beginning of a new section already has
    // its physical page. Consecutive explicit page breaks remain distinct.
    if (!this.populatedPages.has(this.page.index) && this.boundary === 'section') { this.boundary = 'page'; this.columnStartReason = 'explicit'; return }
    this.newPage('page')
  }

  private newPage(reason: 'page' | 'overflow' | 'paragraph'): void {
    this.logicalPageNumber++
    this.activatePage(this.appendPage(this.logicalPageNumber, false))
    this.boundary = reason === 'page' || reason === 'paragraph' ? 'page' : undefined
    this.columnStartReason = reason === 'overflow' ? 'overflow-page' : reason === 'paragraph' ? 'paragraph-break' : 'explicit'
    this.auxiliarySegment?.onPageStart?.(this)
    this.options.onPageStart?.(this)
  }

  private compatiblePage(config: EffectiveDocumentSectionSetup, includeMargins: boolean): boolean {
    if (!equal(this.page.width, config.page.width) || !equal(this.page.height, config.page.height) || this.page.orientation !== config.orientation) return false
    if (!includeMargins) return true
    return equal(this.page.content.x - this.page.x, config.page.marginLeft)
      && equal(this.page.content.y - this.page.y, config.page.marginTop)
      && equal(this.page.width - this.page.content.width - (this.page.content.x - this.page.x), config.page.marginRight)
      && equal(this.page.height - this.page.content.height - (this.page.content.y - this.page.y), config.page.marginBottom)
  }

  columnsChange(sectionId: string): boolean {
    const config = this.settings.get(sectionId)
    if (!config) throw new RangeError(`Unknown document section: ${sectionId}`)
    let start = this.page.content.x
    return config.columns.length !== this.section.columns.length || config.columns.some((expected, index) => {
      const column = this.section.columns[index]!, changed = !equal(column.width, expected.width) || !equal(column.x, start)
      start += expected.width + expected.paddingEnd; return changed
    })
  }

  /** ONLYOFFICE Word SDK 9.4.0 build 129, sdkjs/word/sdk-all.js:10563-10569
   * (web-comp 99dbe255893b82fba46b82b337c571eb7d41f668): the continuous
   * section and column balance branch requires the physical page's existing
   * footnote columns to be empty. Allow only boundaries that have passed our
   * independent-band trial. Authored section breaks stay continuous. */
  continuousSectionBlockedByFootnotes(sectionId: string): boolean {
    const capacity = this.options.footnoteSectionCapacity?.get(this.page.index)
    if (capacity?.continuation || this.options.splitContinuousFootnotes?.has(sectionId) && this.populatedPages.has(this.page.index)) return true
    return !!capacity && !capacity.sharedBoundaries?.has(sectionId)
      && this.page.sections.some(section => capacity.referenceSections.has(section.sectionId))
  }

  startSection(sectionId: string, type: DocumentSectionBreakType): void {
    const config = this.settings.get(sectionId)
    if (!config) throw new RangeError(`Unknown document section: ${sectionId}`)
    this.columnStartReason = 'section'
    const sectionType = type === 'unspecified' ? 'nextPage' : type
    const previousNumber = this.logicalPageNumber, previousColumn = this.column.index, previousTop = this.section.y
    const physicalCompatible = this.compatiblePage(config, false), marginsCompatible = this.compatiblePage(config, true)
    const bottom = this.section.y + this.section.usedHeight
    const columnsFit = config.columns.length > 0 && config.columns.every(column => column.width > 0)
    const blockedByFootnotes = sectionType === 'continuous' && this.continuousSectionBlockedByFootnotes(sectionId)
    const reusePageBoundary = !blockedByFootnotes && !this.populatedPages.has(this.page.index) && this.boundary === 'page'
      && (sectionType === 'nextPage' || sectionType === 'continuous')
    this.config = config
    this.logicalPageNumber = config.pageNumberStart ?? previousNumber
    this.numberingStart = this.logicalPageNumber

    if (!reusePageBoundary && !blockedByFootnotes && sectionType === 'continuous' && physicalCompatible && columnsFit
      && bottom < this.section.y + this.section.height - EPSILON) {
      this.firstSectionPages.set(sectionId, this.page.index)
      this.activateSection(this.createSection(this.page, bottom))
      this.boundary = undefined
      return
    }
    if (sectionType === 'nextColumn' && marginsCompatible && columnsFit && previousColumn + 1 < config.columnCount) {
      this.firstSectionPages.set(sectionId, this.page.index)
      const fragment = this.createSection(this.page, previousTop)
      fragment.columns.slice(0, previousColumn + 1).forEach(column => { column.full = true })
      this.activateSection(fragment, previousColumn + 1)
      this.boundary = undefined
      return
    }

    let pageNumber = config.pageNumberStart ?? previousNumber + (reusePageBoundary ? 0 : 1)
    if (reusePageBoundary) this.pages.pop()
    if (sectionType === 'nextPage' && config.pageNumberStart !== undefined && this.oddEvenSections.has(sectionId)
      && (this.pages.length + 1) % 2 !== config.pageNumberStart % 2) this.appendPage(previousNumber + 1, true)
    if ((sectionType === 'evenPage' || sectionType === 'oddPage') && pageNumber % 2 !== (sectionType === 'evenPage' ? 0 : 1)) {
      this.appendPage(pageNumber, true)
      pageNumber++
    }
    this.logicalPageNumber = pageNumber
    this.numberingStart = pageNumber
    this.firstSectionPages.set(sectionId, this.pages.length)
    this.activatePage(this.appendPage(pageNumber, false))
    this.boundary = 'section'
  }

  private appendPage(pageNumber: number, isParityBlank: boolean): LayoutPage {
    if (this.pages.length >= DOCUMENT_PHYSICAL_FRAME_LIMIT) throw new RangeError('文档排版超过单次物理页预算。')
    const local = this.pages.length, retained = this.replayingFrames ? this.committedFrames.get(local) : undefined
    // A provider owns physical frames by local index. Section/numbering
    // changes can move the same source boundary within those retained frames;
    // they do not authorize a second external allocation at the same index.
    // Managed parent providers can reconnect with replayPageFrame below.
    const reusable = retained !== undefined
    const frame = reusable ? this.options.replayPageFrame?.(local) ?? retained!.frame : this.options.pageFrame?.(local)
    if (frame && (!reusable || this.options.replayPageFrame)) {
      const snapshot = retainFrame(frame)
      if (!retained || JSON.stringify(retained.frame) !== JSON.stringify(snapshot)) this.frameDiscovery++
      this.committedFrames.set(local, { frame: snapshot, sectionId: this.config.sectionId, number: pageNumber, blank: isParityBlank })
    }
    const page = this.pageGeometry(pageNumber, isParityBlank, frame)
    const reserved = this.pageReservation(page)
    this.maximumHeights.set(page.index, frame?.maximumContentHeight ?? page.content.height - reserved)
    if (frame?.sectionFrame) this.sectionFrames.set(page.index, { ...frame.sectionFrame })
    if (frame?.columnCount !== undefined || frame?.columnProperties) this.frameColumns.set(page.index, { count: frame.columnProperties?.length ?? frame.columnCount!, gap: frame.columnGap ?? 0, columns: frame.columnProperties,
      heights: frame.columnHeights, maximumHeights: frame.maximumColumnContentHeights, topOffsets: frame.columnTopOffsets })
    this.pages.push(page)
    return page
  }

  private pageGeometry(pageNumber: number, isParityBlank: boolean, frame?: DocumentFlowPageFrame,
    sequence?: { index: number; previous?: LayoutPage }): LayoutPage {
    const setup = this.config.page, previous = sequence?.previous ?? this.pages.at(-1), index = sequence?.index ?? this.pages.length
    const y = previous ? previous.y + previous.height + PAGE_GAP : PAGE_INSET
    return {
      index, x: PAGE_INSET, y, width: setup.width, height: setup.height, orientation: this.config.orientation,
      content: { x: PAGE_INSET + setup.marginLeft, y: y + setup.marginTop,
        width: setup.width - setup.marginLeft - setup.marginRight, height: setup.height - setup.marginTop - setup.marginBottom },
      sectionId: this.config.sectionId, pageNumber, pageNumberStart: this.numberingStart,
      sectionPageIndex: index - (this.firstSectionPages.get(this.config.sectionId) ?? index), isParityBlank,
      ...(frame ? { ...frame, content: { ...frame.content } } : {}), sections: [],
    }
  }

  private pageReservation(page: LayoutPage): number {
    const reserved = this.options.reservedPageBottom?.get(page.index) ?? 0
    if (!Number.isFinite(reserved) || reserved < 0 || reserved > page.content.height) throw new RangeError('脚注预留空间必须位于真实页面内容高度内。')
    return reserved
  }

  private columnReservation(page: LayoutPage, column: number): number {
    const columns = this.options.reservedColumnBottom?.get(page.index)
    const value = !this.independentAuxiliaryColumn && columns?.sectionId === this.config.sectionId ? columns.heights[column] : undefined
    if (value === undefined) return this.pageReservation(page)
    if (!Number.isFinite(value) || value < 0 || value > page.content.height) throw new RangeError('脚注栏预留空间必须位于真实页面内容高度内。')
    return value
  }

  private activatePage(page: LayoutPage): void {
    this.page = page
    this.activateSection(this.createSection(page, this.sectionFrames.get(page.index)?.y ?? page.content.y))
  }

  private createSection(page: LayoutPage, y: number): LayoutSection {
    const section = this.sectionGeometry(page, y)
    this.fragment++
    page.sections.push(section)
    return section
  }

  private sectionGeometry(page: LayoutPage, y: number, preview?: DocumentFlowPageFrame): LayoutSection {
    const frame = preview && (preview.columnCount !== undefined || preview.columnProperties)
      ? { count: preview.columnProperties?.length ?? preview.columnCount!, gap: preview.columnGap ?? 0, columns: preview.columnProperties,
        heights: preview.columnHeights, maximumHeights: preview.maximumColumnContentHeights, topOffsets: preview.columnTopOffsets }
      : this.frameColumns.get(page.index)
    const bounds = preview?.sectionFrame ?? this.sectionFrames.get(page.index) ?? page.content
    const dimensions = this.independentAuxiliaryColumn ? [{ width: page.content.width, paddingEnd: 0 }]
      : frame ? documentSectionColumns({ columnCount: frame.count, columnGap: frame.gap, columnProperties: frame.columns }, bounds.width)
        : documentSectionColumns({ columnProperties: this.config.columns }, bounds.width)
    const available = bounds.y + bounds.height - (this.auxiliarySegment?.reservedBottom?.(page) ?? 0) - y
    let x = bounds.x
    const columns = dimensions.map((column, index): LayoutColumn => {
      const cap = this.independentAuxiliaryColumn ? undefined : frame?.heights?.[index]
      const topOffset = this.independentAuxiliaryColumn ? 0 : frame?.topOffsets?.[index] ?? 0
      if (cap !== undefined && (!Number.isFinite(cap) || cap < 0)
        && !(cap === Number.POSITIVE_INFINITY && available === Number.POSITIVE_INFINITY)) throw new RangeError('派生栏高度无效。')
      if (!Number.isFinite(topOffset) || topOffset < 0) throw new RangeError('派生栏起点无效。')
      const height = Math.max(0, Math.min(available - topOffset - this.columnReservation(page, index), cap ?? Infinity))
      const result = { index, x, y: y + topOffset, width: column.width, height, usedHeight: 0, full: false }
      x += column.width + column.paddingEnd; return result
    })
    return { fragment: this.fragment, sectionId: this.config.sectionId,
      x: bounds.x, y, width: bounds.width, height: Math.max(0, ...columns.map(column => column.height)), columns, usedHeight: 0,
      hasExplicitColumnBreak: false, columnSeparator: this.config.columnSeparator }
  }

  private activateSection(section: LayoutSection, column = 0): void {
    this.section = section
    this.column = section.columns[column]!
    if (this.columnInsets.length) this.applyColumnInsets(this.column)
    this.cursor = this.column.y
    for (const placement of this.floatingTablePlacements.get(this.page.index) ?? []) this.recordFloatingTableHeight(placement)
  }
}
