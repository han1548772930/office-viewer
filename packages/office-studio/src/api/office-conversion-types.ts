import type { ExportOptions } from '../services/exportService'
import type { ImportOptions } from '../services/wasmAdapter'

export const ExchangeFormat = Object.freeze({ XLSX: 'xlsx', XLSB: 'xlsb', CSV: 'csv', TSV: 'tsv', DOCX: 'docx', PDF: 'pdf' } as const)
export type ExchangeFormat = typeof ExchangeFormat[keyof typeof ExchangeFormat]
export const ExchangeDocType = Object.freeze({ MODERN: 'modern', TRADITIONAL: 'traditional' } as const)
export type ExchangeDocType = typeof ExchangeDocType[keyof typeof ExchangeDocType]
export interface IExchangeDocImportOption extends ImportOptions { docType?: ExchangeDocType }
export interface IExchangeOleExportOption extends ExportOptions { oleAttachmentSource?: 'original' | 'online' }
export interface IWorksheetMetaJson {
  type?: number; id: string; name: string; rowCount: number; columnCount: number; originalMeta: string
}
export interface IWorkbookMetaJson {
  unitID: string; rev: number; creator: string; name: string; sheetOrder: string[]
  sheets: Record<string, IWorksheetMetaJson>; resources: Array<{ name: string; data: string }>
  blockMeta: Record<string, { sheetID: string; blocks: string[] }>; originalMeta: string
}
export interface IDocumentMetaJson {
  unitID: string; rev: number; creator: string; name: string; resources: Array<{ name: string; data: string }>; originalMeta: string
}
export interface ISheetBlockData { id: string; startRow: number; endRow: number; data: string }
export interface ISnapshotJson {
  unitID: string; type: 1 | 2; rev: number; workbook: Partial<IWorkbookMetaJson>; doc: Partial<IDocumentMetaJson>
}
export interface ISnapshotBlockJson { snapshot: ISnapshotJson; sheetBlocks: Record<string, ISheetBlockData> }
/** The public response may contain decoded browser bytes or JSON/base64
 * transport values. Both are decoded locally without any Exchange service. */
export interface ISnapshotBlockJsonResponse {
  snapshot: {
    unitID?: string; type?: number; rev?: number
    workbook?: Partial<Omit<IWorkbookMetaJson, 'originalMeta' | 'sheets'>> & {
      originalMeta?: string | Uint8Array
      sheets?: Record<string, Partial<Omit<IWorksheetMetaJson, 'originalMeta'>> & { originalMeta?: string | Uint8Array }>
    }
    doc?: Partial<Omit<IDocumentMetaJson, 'originalMeta'>> & { originalMeta?: string | Uint8Array }
  }
  sheetBlocks?: Record<string, Partial<Omit<ISheetBlockData, 'data'>> & { data?: string | Uint8Array }>
}
