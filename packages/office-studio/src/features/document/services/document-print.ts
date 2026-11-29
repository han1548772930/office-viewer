import type { DocumentModel } from '../../../domain/model'
import { prepareDocumentPrint } from '../printing/document-print-preparation'
import { outputDocumentPrint } from '../printing/document-print-output'
import type { DocumentPrintOptions } from '../printing/document-print-task'

export { prepareDocumentPrint, selectDocumentPrintPages } from '../printing/document-print-preparation'
export { normalizeDocumentPrintSettings, DocumentPrintError } from '../printing/document-print-task'
export type { DocumentPrintOptions, DocumentPrintSettings } from '../printing/document-print-task'

/** Physical pages share editor layout/scene after real font/media preparation
 * and independent view/print authorization. */
export async function printDocumentModel(model: DocumentModel, options: DocumentPrintOptions = {}): Promise<boolean> {
  const prepared = await prepareDocumentPrint(model, options)
  try { return await outputDocumentPrint(prepared) } finally { prepared.dispose() }
}
