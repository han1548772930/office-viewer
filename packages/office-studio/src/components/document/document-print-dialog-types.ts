import type { DocumentPrintSettings } from '../../features/document/printing/document-print-task'
export interface DocumentPrintDialogRequest { key: number; name: string; pageCount: number; canPrintSelection?: boolean; drawingSelection?: boolean; auxiliarySelection?: boolean; settings: DocumentPrintSettings }
