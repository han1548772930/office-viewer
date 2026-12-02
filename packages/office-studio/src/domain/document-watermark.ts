import type { SheetWatermarkModel } from './sheet-watermark'

export type DocumentWatermarkScope = { kind: 'document' } | { kind: 'section'; sectionId: string }
  | { kind: 'pages'; startPage: number; endPage: number }
export interface DocumentWatermarkPositionAxis {
  relativeTo: 'page' | 'margin' | 'leftMargin' | 'rightMargin' | 'topMargin' | 'bottomMargin' | 'insideMargin' | 'outsideMargin' | 'column' | 'paragraph' | 'character' | 'line'
  align: 'absolute' | 'start' | 'center' | 'end' | 'inside' | 'outside'; offset: number
}
/** Native positioning resolves against the one physical Docs layout. The
 * initial author coordinates remain editable deltas from this source. */
export interface DocumentWatermarkPlacement {
  width: number; height: number; baseX: number; baseY: number
  horizontal: DocumentWatermarkPositionAxis; vertical: DocumentWatermarkPositionAxis
  mirrorMargins: boolean; gutter: number; gutterAtTop: boolean; bidi: boolean
  source?: { paragraphIndex: number; offset: number; blockId?: string }
}
export interface DocumentWatermarkRule {
  id: string
  scope: DocumentWatermarkScope
  layer: 'behindText' | 'inFrontOfText'
  watermark: SheetWatermarkModel
  /** Native Word headers may carry distinct watermarks for each story. */
  headerStories?: Array<'header' | 'firstPageHeader' | 'evenPageHeader'>
  placement?: DocumentWatermarkPlacement
}
/** Author objects are independent of the instance viewport watermark. Page
 * ranges use one-based physical page indices, before logical number resets. */
export interface DocumentWatermarkModel { version: 1; rules: DocumentWatermarkRule[] }
