import type { DocumentNoteKind } from './document-kinds'
import type { DocDrawingKind, DocHostKind, DocWrapStyle } from './document-kinds'
import type { DrawingAffineGeometry } from './drawing-affine'
import type { SheetShapeData, ShapeRenderInput } from './sheet-shapes'
import type { SheetDrawingProperties } from './sheet-drawings'

/** Persisted Docs addresses. A public segment ID is resolved at the API
 * boundary; native/local sources retain their actual content owner here. */
export type DocumentDrawingHost =
  | { kind: typeof DocHostKind.Story; sectionId: string; story: 'header' | 'footer' | 'firstPageHeader' | 'firstPageFooter' | 'evenPageHeader' | 'evenPageFooter' }
  | { kind: typeof DocHostKind.Note; noteKind: DocumentNoteKind; noteId: string }
  | { kind: typeof DocHostKind.NoteDecoration; noteKind: DocumentNoteKind; decoration: 'separator' | 'continuationSeparator' | 'continuationNotice'; dormantIndex?: number }

export type DocumentDrawingWrappingStyle = typeof DocWrapStyle[keyof typeof DocWrapStyle]
export type DocumentDrawingWrapSide = 'both' | 'left' | 'right' | 'largest'
export interface DocumentDrawingDistances { top: number; right: number; bottom: number; left: number }
export interface DocumentDrawingPosition { relativeFrom: number; posOffset?: number; align?: number; percent?: number }
export interface DocumentShapeAnchor {
  paragraphId: string
  /** The real U+FFFC run. UTF-16 positions are derived from its current tree,
   * so edits before a paragraph do not replace a stable anchor with an offset. */
  runId: string
}
export interface DocumentShapePlacement {
  host?: DocumentDrawingHost
  anchor: DocumentShapeAnchor
  wrappingStyle: DocumentDrawingWrappingStyle
  /** These fields alone own positioning in the document. The shape's affine
   * geometry is local to its drawing canvas before this origin is applied. */
  positionH?: DocumentDrawingPosition
  positionV?: DocumentDrawingPosition
  distances?: DocumentDrawingDistances
  wrapSide?: DocumentDrawingWrapSide
  layer?: number
  allowOverlap?: boolean
  layoutInCell?: boolean
  lockAnchor?: boolean
}

/** Pure geometry/paint/text/connector/SmartArt data share the existing engine.
 * The Docs DTO has no worksheet ID, marker, row or column placement. */
export interface DocumentDrawingShapeDTO extends ShapeRenderInput {
  placement: DocumentShapePlacement
}

export type DocumentDrawingLeafRef = { kind: Exclude<typeof DocDrawingKind[keyof typeof DocDrawingKind], typeof DocDrawingKind.Group>; id: string }
export type DocumentDrawingRef = DocumentDrawingLeafRef | { kind: typeof DocDrawingKind.Group; id: string }
export interface DocumentDrawingGroup extends SheetDrawingProperties {
  id: string
  members: DocumentDrawingRef[]
  /** Frame in the same host drawing coordinate space as the members. */
  frame: DrawingAffineGeometry
  host?: DocumentDrawingHost
  /** One real anchor owns the composed object's flow; member anchors remain
   * available for ungroup, text edits and native/source correspondence. */
  placement?: DocumentShapePlacement
  metadata?: Record<string, unknown>
}
export interface DocumentDrawingState {
  version: 1
  revision: number
  /** Back to front; each known owner has exactly one root/group membership. */
  rootOrder: DocumentDrawingRef[]
  groups: DocumentDrawingGroup[]
}

/** Reference only. DocumentModel.shapes is the sole shape author-data owner. */
export interface DocumentShapeAtom { version: 1; shapeId: string; runId: string }
export interface DocumentShapeParagraphAnchorInput {
  paragraphId: string
  segmentId?: string
  position?: 'paragraph-start' | 'paragraph-end' | 'offset'
  offset?: number
}
export interface DocumentShapeCreateInput {
  id?: string
  name?: string
  description?: string
  visible?: boolean
  selectable?: boolean
  source?: DocumentDrawingShapeDTO['source']
  shapeType?: string
  shapeData?: SheetShapeData
  placement: {
    wrappingStyle: DocumentDrawingWrappingStyle
    anchor: DocumentShapeParagraphAnchorInput
    position?: { horizontalOffset?: number; verticalOffset?: number; verticalRelativeFrom?: 0 | 1 }
  }
  transform?: { width?: number; height?: number; rotation?: number }
  metadata?: Record<string, unknown>
}
