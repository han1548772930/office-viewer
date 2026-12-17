import type { DocumentCalloutConfig, DocumentDefaultStyle, DocumentPageField } from '../../../domain/model'
import type { DocumentImage, DocumentRun, DocumentTableCellMargin, DocumentTableBorder, DocumentTableBorderSide, TextTarget } from '../model/document-model'
import type { LatexLayout } from '../latex/latex-formula'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import type { DocumentNoteKind } from '../notes/document-note-types'
import type { DocumentImageCrop, DocumentImageWrappingStyle } from '../images/document-image-model'
import type { DocumentImageBox } from './document-image-layout'
import type { DocumentDrawingShapeDTO } from '../../../domain/document-shapes'
import type {DocumentDrawingChartDTO} from '../../../domain/document-charts'
import type {DocumentChartGlyph} from './document-chart-layout'
import type { DocumentShapeGlyph, DocumentShapeLayoutGroup } from './document-shape-layout'
import type { DocumentBidiParagraph, DocumentTextDirection } from './document-bidi-line'
import type { DocumentShapedCluster, DocumentShapedText, DocumentShapingContext } from './document-shaped-text'
import type { DocumentMathVector } from '../latex/latex-mathjax-types'

export interface DocumentPaginationProgress {
  completed: number
  total: number
  phase?: 'table-widths' | 'table-cells' | 'paragraph-text' | 'paragraph-lines'
}

export function completeDocumentLayout<T>(steps: Generator<DocumentPaginationProgress, T>): T {
  for (let step = steps.next(); ; step = steps.next()) {
    if (step.done) return step.value
  }
}

export interface LayoutRect { x: number; y: number; width: number; height: number }
export type DocumentPageLayoutType = 'vertical' | 'horizontal'
export interface LayoutFlowLocation {
  sectionId: string; sectionFragment: number; column: number
  /** Screen-only outer table window. It can extend horizontally beyond the paper. */
  tableViewportBounds?: Pick<LayoutRect, 'x' | 'width'>
  /** Table owning this strip, including nested content. Layout-only. */
  tableRootId?: string
  /** Wide nested tables, from the outer cell to the innermost owner. */
  tableWindowPath?: readonly string[]
  /** Horizontal content clip relative to the item, before clipping to its parent cell. */
  tableInnerClip?: { left: number; width: number }
}
export type LayoutTabLeader = 'none' | 'dots' | 'dashes' | 'underline' | 'heavy' | 'middleDots'
/** A transient destination in wrapped text; right is CSS px from the line's text origin.
 * Omitted alignment retains the existing right-aligned page-tab contract. */
export interface LayoutRightTabStop { offset: number; right?: number; leader: LayoutTabLeader; alignment?: 'left' | 'right' }
export interface LayoutTabGlyph {
  leader: LayoutTabLeader; leaderText: string; leaderWidth: number
  /** Resolved native stop from the paragraph origin, independent of the glyph gap. */
  positionPx?: number
  alignment?: 'left' | 'center' | 'right' | 'decimal'
}
export interface LayoutNoteGlyphAddress { noteKind: DocumentNoteKind; noteId: string; role: 'reference' | 'bodyLabel'; markerId?: string }
export interface LayoutNoteGlyphDisplay { noteKind: DocumentNoteKind; noteId: string; label: string; textStyle?: DocumentDefaultStyle['text']; baseTextStyle?: DocumentDefaultStyle['text'] }
export interface LayoutPositionedNoteGlyphDisplay extends LayoutNoteGlyphDisplay {
  markerId: string
  offset: number
  noteReferenceCount: number
  revision?: 'insertion' | 'deletion'
}
export interface DocumentGridMetrics {
  spacing?: number
  centered?: boolean
  pitch?: number
  adjustInTable?: boolean
}
/** Display replacements retain source run IDs and UTF-16 spans; leading labels have no source characters. */
export interface DocumentTextLayoutDisplay {
  gridMetrics?: DocumentGridMetrics
  sectionGridMetrics?: ReadonlyMap<string, DocumentGridMetrics | undefined>
  combControls?: ReadonlyMap<string, readonly import('../../../domain/model').DocumentContentControl[]>
  /** Derived compatibility context shared by body, cell and story measurements. */
  paragraphBorderTraditional?: boolean
  /** Derived document settings for nested cell paragraph pagination. */
  paragraphCompatibilityMode?: number
  paragraphKeepLinesDefault?: boolean
  /** Derived native TOC named-style indents, kept outside the author snapshot. */
  tocTitleTabOffsets?: readonly number[]
  /** Typed native hanging-indent tab setting; absent keeps entry provenance. */
  tocNoTabHangIndent?: boolean
  doNotExpandShiftReturn?: boolean
  /** Authored native default stop in layout pixels, or the fixed source fallback. */
  tocDefaultTabStop?: number
  tabCharacterGrid?: number
  sectionTabGrids?: ReadonlyMap<string, number | undefined>
  shapes?: ReadonlyMap<string, DocumentDrawingShapeDTO>
  charts?:ReadonlyMap<string,DocumentDrawingChartDTO>
  shapeGroups?: ReadonlyMap<string, DocumentShapeLayoutGroup>
  drawingGroups?:ReadonlyMap<string,DocumentShapeLayoutGroup>
  references?: ReadonlyMap<string, LayoutNoteGlyphDisplay>
  leadingLabels?: ReadonlyMap<string, LayoutNoteGlyphDisplay>
  positionedNoteLabels?: ReadonlyMap<string, readonly LayoutPositionedNoteGlyphDisplay[]>
}
export interface LayoutGlyph extends LayoutRect {
  /** Original layout coordinates before page presentation and table viewport shifts. */
  drawingSourceX?: number
  /** Ink and logical cell have separate bounds when snapped to characters. */
  gridInkOffset?: number
  gridInkWidth?: number
  drawingSourceY?: number
  comb?: import('./document-form-comb-layout').DocumentCombGlyph
  /** Transient physical-line substitution (SHY -> hyphen); text/offset/end remain source coordinates. */
  displayText?: string
  text: string; offset: number; end: number; run: DocumentRun; font: string; naturalWidth?: number; bidiLevel?: number; bidiBaseLevel?: number; direction?: 'ltr' | 'rtl'; shaped?: DocumentShapedCluster; latex?: LatexLayout; latexError?: { message: string; offset: number }; shapeAtom?: DocumentShapeGlyph; chartAtom?:DocumentChartGlyph; imageAtom?: { imageId: string; image: DocumentImage; box: DocumentImageBox;group?:DocumentShapeLayoutGroup;origin?:{dx:number;dy:number} }; tab?: LayoutTabGlyph; note?: LayoutNoteGlyphAddress
}
export interface LayoutLine extends LayoutRect, Partial<LayoutFlowLocation> {
  /** Logical distance to the vertical baseline before the quarter turn. */
  verticalBaseline?: number
  bottomToTop?: boolean
  rotateEastAsian?: boolean
  /** Undo this offset when the owning row is split into physical slices. */
  verticalCellAlignmentShift?: number
  /** A zero-height cell terminator remains addressable by its source range. */
  hiddenCellEndMark?: true
  cellEndCaretExtent?: number
  /** One child viewport occupies this full flow rectangle; source text stays in the host model. */
  embedded?: true
  host?: DocumentAuxiliaryBlockHost
  rowKey?: string; fragmentIndex?: number; fragmentCount?: number
  paragraphBorderFrame?: { xOffset: number; width: number; topOffset?: number; bottomOffset?: number }
  /** Relative physical paragraph origin, independent from list and first-line indents. */
  paragraphOriginXOffset?: number
  /** Reserved border/paragraph space retained when a table suffix is rewrapped. */
  paragraphBorderContinuationOffset?: number
  paragraphBorderOpeningHeight?: number
  /** Derived first-line spacing, retained by column replay without changing author style. */
  paragraphSpaceBefore?: number
  target: TextTarget; start: number; end: number; baseline: number; glyphLineHeight?: number; glyphs: LayoutGlyph[]; page: number
  direction?: 'ltr' | 'rtl'
  clip?: LayoutRect; tableCellId?: string; repeatedHeader?: boolean
  /** Absolute Canvas x positions of native paragraph bar stops; derived decoration only. */
  tabBars?: number[]
  /** A physical input line shares this image's bounds while retaining paragraph markers outside them. */
  pictureInputAnchorImageId?: string
  marker?: string; markerStyle?: { x: number; width?: number; font: string; color: string; picture?: true }
  checklist?: { blockId: string; checked: boolean }; codeBlock?: { language: string; lineNumber: number; containerId?: string; sourceOffset?: number; showLineNumbers?: boolean; numberVisible?: boolean; gutterX?: number; gutterClip?: LayoutRect }
}
export interface LayoutColumn extends LayoutRect { index: number; usedHeight: number; full: boolean }
/** A physical page can contain several sections, including a NEXT_COLUMN fragment. */
export interface LayoutSection extends LayoutRect {
  fragment: number; sectionId: string; columns: LayoutColumn[]; usedHeight: number; hasExplicitColumnBreak: boolean; columnSeparator: 'none' | 'line'
}
export interface LayoutPage extends LayoutRect {
  index: number; content: LayoutRect; sectionId: string; pageNumber: number; pageNumberStart: number
  sectionPageIndex: number; orientation: 'portrait' | 'landscape'; sections: LayoutSection[]; isParityBlank: boolean
}
export interface LayoutCell extends LayoutRect, Partial<LayoutFlowLocation> {
  host?: DocumentAuxiliaryBlockHost
  target: TextTarget; fill: string; page: number; clip?: LayoutRect
  tableId?: string; cellId?: string; row?: number; columnIndex?: number; rowSpan?: number; colSpan?: number; depth?: number
  /** Local document units. Hit testing keeps the full logical grid rectangle. */
  spacingInsets?: DocumentTableCellMargin
  contentMargin?: DocumentTableCellMargin
  /** Source rows inside a vertical merge retain independent page-start borders. */
  pageFrameBorders?: Partial<Record<'top' | 'bottom', DocumentTableBorder>>
  mergePageTops?: Array<{ row: number; border: DocumentTableBorder; frame?: DocumentTableBorder; right: DocumentTableBorder }>
  /** Per-row side runs relative to this physical slice, never source coordinates. */
  continuationSides?: Array<{ start: number; end: number; right: DocumentTableBorder }>
  continuationTop?: DocumentTableBorder
  borders?: Record<DocumentTableBorderSide, DocumentTableBorder>; continuedBefore?: boolean; continuedAfter?: boolean; repeatedHeader?: boolean
}
export interface LayoutImage extends LayoutRect, Partial<LayoutFlowLocation> {
  /** Page/margin floating anchors ignore the owning cell's text alignment. */
  fixedCellAnchor?: true
  /** Removed when a split vertical cell restores its first-column alignment. */
  verticalCellAlignmentShift?: number
  drawingGroupId?:string
  groupInstanceKey?: string
  localGeometry?:import('../../../domain/drawing-affine').DrawingAffineGeometry
  host?: DocumentAuxiliaryBlockHost
  blockId: string; src: string; alt: string; page: number; clip?: LayoutRect; tableCellId?: string; repeatedHeader?: boolean
  /** Display only. Relative coordinates follow page and column translations. */
  noteBodyLabel?: { glyph: LayoutGlyph; baseline: number; clipWidth?: number; vertical?: 'up' | 'down'; following?: readonly { glyph: LayoutGlyph; baseline: number }[] }
  listMarkerTarget?: TextTarget
  anchor?: { target: TextTarget; startOffset: number; endOffset: number }
  objectImage?: boolean; angle?: number; flipX?: boolean; flipY?: boolean; crop?: DocumentImageCrop; paintWidth?: number; paintHeight?: number; wrappingStyle?: DocumentImageWrappingStyle; layer?: number
}
export interface LayoutDivider extends LayoutRect, Partial<LayoutFlowLocation> {
  tableCellId?: string; verticalCellAlignmentShift?: number
  /** Separate marker rows keep visibility tied to their source picture. */
  noteLabelImageId?: string
  /** Only the first band of a leading note divider owns its paragraph label. */
  noteBodyLabel?: LayoutImage['noteBodyLabel']
  page: number; blockId?: string; clip?: LayoutRect; host?: DocumentAuxiliaryBlockHost; color?: string; style?: 'solid' | 'dot' | 'dash'; noteSeparator?: boolean
  vertical?: true
  paragraphBorderSide?: 'top' | 'left' | 'bottom' | 'right' | 'between'
}
export interface LayoutContainerDecoration extends LayoutRect, Partial<LayoutFlowLocation> {
  tableCellId?: string; verticalCellAlignmentShift?: number
  blockId: string; kind: 'quote' | 'callout' | 'code' | 'columns'; page: number; host?: DocumentAuxiliaryBlockHost; clip?: LayoutRect
  callout?: DocumentCalloutConfig; calloutFirstLineOffset?: number; quoteLineColor?: string; first: boolean; last: boolean; tableDepth?: number
  cellDirection?: 'tbRlV' | 'tbLrV' | 'btLr'
  /** Physical location of this strip in the unsliced vertical decoration. */
  verticalFragment?: { offset: number; extent: number }
  codeWrap?: boolean
  columnGroup?: { columnIds: string[]; widths: number[]; gap: number; horizontalPadding: number; minHeight: number; stacked: boolean }
}
export interface LayoutTableRowMetric { resizeInset?: number; spacingFrame?: import('./document-table-spacing').DocumentTableFrame; row: number; id: string; y: number; height: number; contentHeight?: number }
/** A table can have several fragments on pages/columns; repeated headers share model IDs. */
export interface LayoutTableFragment extends LayoutRect, Partial<LayoutFlowLocation> {
  /** Per-strip outer clearance does not belong to a logical row. */
  gridInsetTop?: number
  gridInsetBottom?: number
  /** Distance from the frame origin to the physical column grid. */
  gridInsetLeft?: number
  /** A declared table width survives measurement separately from grid widths. */
  explicitTableWidth?: boolean
  nestedViewportWidth?: number
  /** The opening fragment's offsets from the column and the unpositioned text cursor. */
  textAnchorOffset?: Pick<LayoutRect, 'x' | 'y'>
  /** A floating table is constrained to the paper rather than the text column. */
  floatingTable?: boolean
  /** Transient source cursor for a repeated pagination pass; never serialized into a document. */
  sourceContinuation?: import('./document-block-continuation').DocumentTableSourceContinuation
  host?: DocumentAuxiliaryBlockHost
  tableId: string; page: number; depth: number; sourceStart: number; sourceEnd: number
  columnWidths: number[]; rows: LayoutTableRowMetric[]; repeatedHeader: boolean; continuedBefore: boolean; continuedAfter: boolean
  clip?: LayoutRect
}
/** Real positions on either side of an authored break, published by the same
 * pagination pass. These cursors are transient and never enter author data. */
export interface LayoutSourceBreak extends LayoutRect, Partial<LayoutFlowLocation> {
  /** Relative to the before cursor. The after cursor never repeats this label. */
  noteBodyLabel?: LayoutImage['noteBodyLabel']
  blockId: string; kind: 'pageBreak' | 'columnBreak' | 'sectionBreak'; side: 'before' | 'after'; page: number
  transition: 'none' | 'column' | 'page'
  /** A next-page section reuses this immediately preceding explicit boundary. */
  replacesPageBreakId?: string
  host?: DocumentAuxiliaryBlockHost; clip?: LayoutRect
}
/** A native layout-table row has an author container ID, even when its
 * physical frame contains only minimum-height space and no text target. */
export interface LayoutStructureFragment extends LayoutRect, Partial<LayoutFlowLocation> {
  blockId: string; kind: 'quote' | 'callout' | 'code' | 'columns'; page: number; row: number; columnId?: string
  consumedHeight: number; rowHeight: number; contentComplete: boolean; first: boolean; last: boolean
  host?: DocumentAuxiliaryBlockHost; clip?: LayoutRect
}
export interface LayoutPageContent {
  lines: LayoutLine[]; cells: LayoutCell[]; images: LayoutImage[]; dividers: LayoutDivider[]; columnSeparators: LayoutDivider[]
  containers?: LayoutContainerDecoration[]
}
export const STORY_LINE_HEIGHT = 14
export type LayoutStoryLine = Pick<LayoutLine, 'hiddenCellEndMark' | 'cellEndCaretExtent' | 'repeatedHeader' | 'verticalBaseline' | 'bottomToTop' | 'x' | 'y' | 'width' | 'height' | 'start' | 'end' | 'baseline' | 'glyphs' | 'tabBars' | 'clip'>
export interface LayoutPageHeaderFooter extends LayoutRect {
  page: number; sectionId: string; pageNumber: number; pageNumberStart: number; isParityBlank: boolean
  headerStory: DocumentPageField['story']; footerStory: DocumentPageField['story']; header: string; footer: string
  headerLines: string[]; footerLines: string[]; headerLayoutLines: LayoutStoryLine[]; footerLayoutLines: LayoutStoryLine[]
  headerTop: number; footerBottom: number
  headerBlockLayout?: LayoutAuxiliaryContent; footerBlockLayout?: LayoutAuxiliaryContent
}
export interface LayoutAuxiliaryContent extends LayoutRect {
  host: DocumentAuxiliaryBlockHost; sourceHost: DocumentAuxiliaryBlockHost; page: number
  lines: LayoutLine[]; cells: LayoutCell[]; images: LayoutImage[]; dividers: LayoutDivider[]; tableFragments: LayoutTableFragment[]
  columns?: LayoutColumn[]
  containers?: LayoutContainerDecoration[]
  sourceBreaks?: LayoutSourceBreak[]
  structureFragments?: LayoutStructureFragment[]
  continuedBefore?: boolean; continuedAfter?: boolean
}
/** Separators are independent stories, with no ordinary note editing/hit host. */
export interface LayoutNoteDecoration extends LayoutRect {
  noteKind: DocumentNoteKind; kind: 'separator' | 'continuationSeparator' | 'continuationNotice'; page: number
  /** One real paginated invocation belongs to this normal note, even when
   * the separator/notice alone occupies a preceding or following page. */
  sourceNoteId?: string
  lines: LayoutLine[]; cells: LayoutCell[]; images: LayoutImage[]; dividers: LayoutDivider[]; tableFragments: LayoutTableFragment[]
  continuedBefore?: boolean; continuedAfter?: boolean
  containers?: LayoutContainerDecoration[]
  sourceBreaks?: LayoutSourceBreak[]
  structureFragments?: LayoutStructureFragment[]
}
export interface DocumentLayout {
  width: number; height: number; pages: LayoutPage[]; pageContent: LayoutPageContent[]
  /** Render-only page arrangement; the authoritative pagination stays unchanged. */
  pageLayoutType?: DocumentPageLayoutType
  lines: LayoutLine[]; cells: LayoutCell[]; images: LayoutImage[]; dividers: LayoutDivider[]; columnSeparators: LayoutDivider[]
  pageHeaderFooters: LayoutPageHeaderFooter[]; headings: Array<{ id: string; text: string; level: number; y: number; page: number }>
  tableFragments?: LayoutTableFragment[]
  containers?: LayoutContainerDecoration[]
  sourceBreaks?: LayoutSourceBreak[]
  structureFragments?: LayoutStructureFragment[]
  auxiliaryContent?: LayoutAuxiliaryContent[]
  noteDecorations?: LayoutNoteDecoration[]
  noteLabels?: Map<string, DocumentNoteLabel>
  diagnostics?: Array<{ code: string; message: string; noteKind?: DocumentNoteKind; noteId?: string }>
  /** Explicit independent editing pages; never a replacement for the document's physical pagination. */
  inspectionHost?: DocumentAuxiliaryBlockHost
}
export interface LayoutMeasurer {
  math?(source: string, display: boolean): DocumentMathVector | undefined
  font?(font: string): string
  nativeShape?(text: string, font: string, direction: 'ltr' | 'rtl'): DocumentShapedText
  dispose?(): void
  measure(text: string, font: string, direction?: 'ltr' | 'rtl'): number
  bidi?(text: string, direction?: DocumentTextDirection): DocumentBidiParagraph | undefined
  shape?(text: string, font: string, direction: 'ltr' | 'rtl', context?: DocumentShapingContext): DocumentShapedText | undefined
}
export const PAGE_GAP = 24
export const PAGE_INSET = 28
