import type { PdfSigner } from '../features/pdf/pdf-certificate-signing.ts'
import type { OfficeServiceKey } from './office-plugins.ts'
import type { OfficeParserClient } from '../services/wasmAdapter.ts'
import type { OfficeWriterClient } from '../services/exportService.ts'
import type { ComputeWorkerPort } from '../compute/client.ts'
import type { OfficeSignatureClient } from '../features/signatures/office-signature-types.ts'
import type { PdfImageResolver } from '../features/pdf/pdf-image-source.ts'
import type { PdfOcrServiceFactory } from '../features/pdf/pdf-ocr-model.ts'
import type { PdfFormSubmissionService } from '../features/pdf/pdf-form-submission.ts'

/** Each call creates an independently disposable parser owner. The client must
 * honor the existing typed import/control/budget contract, including file and
 * unit identity. Permission checks remain with the importing command. */
export type OfficeParserFactory = () => OfficeParserClient
/** Creates a writer with independent preparation/Worker ownership. Adapters
 * preserve the protocol 2 control, budgets, warnings and copy metrics. */
export type OfficeWriterFactory = () => OfficeWriterClient
/** Creates an independent transport for the existing compute protocol 2.
 * The factory must preserve cancellation, typed buffers, budgets and metrics;
 * it does not replace permissions, model publication or the formula engine. */
export type OfficeComputeWorkerFactory = () => ComputeWorkerPort
export type OfficeSignatureFactory = () => OfficeSignatureClient
export type OfficeAuxiliaryWorkerKind = 'formulaExpressions' | 'smartArt' | 'pdfWriter' | 'pdfNative' | 'documentSearch'
  | 'documentMath' | 'documentPagination' | 'documentMailMergeQuery' | 'documentSnapshot' | 'documentSpelling' | 'documentChartData' | 'officeSignature' | 'officeOlePreview'
export interface OfficeAuxiliaryWorkerRequest { kind: OfficeAuxiliaryWorkerKind; url: URL; options: WorkerOptions; unitId?: string }
/** The existing feature protocol and authoritative engine remain unchanged. */
export type OfficeAuxiliaryWorkerFactory = (request: Readonly<OfficeAuxiliaryWorkerRequest>) => Worker
export const OFFICE_PLATFORM_SERVICES = Object.freeze({
  parser: Symbol('office.platform.parser') as OfficeServiceKey<OfficeParserFactory>,
  writer: Symbol('office.platform.writer') as OfficeServiceKey<OfficeWriterFactory>,
  computeWorker: Symbol('office.platform.compute-worker') as OfficeServiceKey<OfficeComputeWorkerFactory>,
  signatures: Symbol('office.platform.signatures') as OfficeServiceKey<OfficeSignatureFactory>,
  pdfImageResolver: Symbol('office.platform.pdf-image-resolver') as OfficeServiceKey<PdfImageResolver>,
  pdfSigner: Symbol('office.platform.pdf-signer') as OfficeServiceKey<PdfSigner>,
  pdfOcr: Symbol('office.platform.pdf-ocr') as OfficeServiceKey<PdfOcrServiceFactory>,
  pdfFormSubmission: Symbol('office.platform.pdf-form-submission') as OfficeServiceKey<PdfFormSubmissionService>,
  auxiliaryWorker: Symbol('office.platform.auxiliary-worker') as OfficeServiceKey<OfficeAuxiliaryWorkerFactory>,
})
export function assertOfficePlatformService(key: OfficeServiceKey, value: unknown): void {
  if (key === OFFICE_PLATFORM_SERVICES.pdfFormSubmission) {
    const service = value as PdfFormSubmissionService | undefined
    if (!service || typeof service.submit !== 'function' || !Array.isArray(service.formats)
      || service.supportsPdfGetBody !== undefined && typeof service.supportsPdfGetBody !== 'boolean'
      || service.supportsPdfGetBody === true && !service.formats.includes('pdf')
      || Array.from(service.formats).some(format => !['urlEncoded', 'xfdf', 'fdf', 'pdf'].includes(format))) {
      throw new TypeError('Invalid PDF form submission service.')
    }
  }
  if (key === OFFICE_PLATFORM_SERVICES.pdfImageResolver && typeof value !== 'function') throw new TypeError('Invalid PDF image resolver.')
  if (key === OFFICE_PLATFORM_SERVICES.pdfSigner && typeof value !== 'function') throw new TypeError('Invalid PDF signing service.')
  if (key === OFFICE_PLATFORM_SERVICES.pdfOcr && typeof value !== 'function') throw new TypeError('Invalid PDF OCR service factory.')
  if (key === OFFICE_PLATFORM_SERVICES.parser && typeof value !== 'function') throw new TypeError('办公解析服务必须提供独立解析器工厂。')
  if (key === OFFICE_PLATFORM_SERVICES.writer && typeof value !== 'function') throw new TypeError('办公写出服务必须提供独立写出器工厂。')
  if (key === OFFICE_PLATFORM_SERVICES.computeWorker && typeof value !== 'function') throw new TypeError('办公计算服务必须提供独立 Worker 工厂。')
  if (key === OFFICE_PLATFORM_SERVICES.signatures && typeof value !== 'function') throw new TypeError('办公签名服务必须提供独立签名客户端工厂。')
  if (key === OFFICE_PLATFORM_SERVICES.auxiliaryWorker && typeof value !== 'function') throw new TypeError('办公功能 Worker 服务必须提供独立 Worker 工厂。')
}
