import type { SheetWatermarkModel } from './sheet-watermark'

export type DocumentWatermarkScope = { kind: 'document' } | { kind: 'section'; sectionId: string }
  | { kind: 'pages'; startPage: number; endPage: number }
export interface DocumentWatermarkRule {
  id: string
  scope: DocumentWatermarkScope
  layer: 'behindText' | 'inFrontOfText'
  watermark: SheetWatermarkModel
}
/** Author objects are independent of the instance viewport watermark. Page
 * ranges use one-based physical page indices, before logical number resets. */
export interface DocumentWatermarkModel { version: 1; rules: DocumentWatermarkRule[] }
