import type { DocumentWatermarkModel } from '../../domain/document-watermark'
import type { SheetWatermarkUser } from '../../domain/sheet-watermark'

export interface DocumentWatermarkDialogRequest {
  key: number
  watermark: DocumentWatermarkModel
  sections: Array<{ id: string; label: string }>
  page: { width: number; height: number; index: number }
  userId: string
  user?: SheetWatermarkUser
}
