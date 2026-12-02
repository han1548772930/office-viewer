import type { DocumentWatermarkModel, DocumentWatermarkRule } from '../../domain/document-watermark'
import type { SheetWatermarkUser } from '../../domain/sheet-watermark'

export interface DocumentWatermarkDialogRequest {
  key: number
  watermark: DocumentWatermarkModel
  sections: Array<{ id: string; label: string }>
  page: { width: number; height: number; index: number }
  userId: string
  user?: SheetWatermarkUser
  sources?: Array<{ sectionId: string; story: 'header' | 'firstPageHeader' | 'evenPageHeader'; blockId: string; paragraphIndex: number; length: number; label: string }>
  resolvedPositions?: Record<string, { x: number; y: number }>
  resolvePosition?(rule: DocumentWatermarkRule): { x: number; y: number } | undefined
}
