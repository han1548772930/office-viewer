import { assertWasmProtocol, isWasmRecord, requireWasmMemory, WasmProtocolError } from '../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { OfficeWriterOptions } from './export-contracts.ts'

export interface ParserWasmModule {
  default(): Promise<unknown>
  parser_protocol_version(): number
  parse_office(bytes: Uint8Array, fileName: string, context: WasmTaskControl): Promise<unknown>
  normalize_document_snapshot(bytes: Uint8Array, context: WasmTaskControl): Promise<unknown>
}
export interface WriterWasmResult {
  copy_bytes(): Uint8Array
  metadata(): unknown
  free(): void
}
export interface SignatureWasmInspection {
  copy_material(): Uint8Array
  metadata(): unknown
  free(): void
}
export interface SignatureWasmPreparation extends SignatureWasmInspection {
  finish_signature(value: Uint8Array): WriterWasmResult
  create_timestamp_request(value: Uint8Array, nonce: Uint8Array): Uint8Array
  finish_timestamped_signature(response: Uint8Array): WriterWasmResult
}
export interface SignatureWasmArchivePreparation {
  retained_bytes(): number
  copy_request(): Uint8Array
  finish_archive_timestamp(response: Uint8Array): WriterWasmResult
  free(): void
}
export interface SignatureWasmArchiveEvidence {
  kind: 'certificate' | 'crl' | 'ocsp'
  timestampIndex?: number
}
export interface SignatureWasmPrivateKey {
  copy_key(): Uint8Array
  metadata(): unknown
  free(): void
}
export interface SignatureWasmPkcs12 {
  copy_key(index: number): Uint8Array
  copy_certificate(index: number): Uint8Array
  metadata(): unknown
  free(): void
}
export interface PdfWriterWasmOwner {
  progress(): unknown
  append_page(page: unknown, bytes: Uint8Array): unknown
  finish(): WriterWasmResult
  free(): void
}
export interface WriterWasmModule {
  default(): Promise<unknown>
  writer_protocol_version(): number
  writer_formats(): unknown
  write_ole_preview?(input: Uint8Array, mime: string, context: WasmTaskControl): Promise<WriterWasmResult>
  write_office_utf8(kind: string, data: Uint8Array, context: WasmTaskControl, options: OfficeWriterOptions): Promise<WriterWasmResult>
  create_pdf_writer_utf8(context: WasmTaskControl, title: Uint8Array): PdfWriterWasmOwner
  inspect_package_signatures_with_references(bytes: Uint8Array, context: WasmTaskControl,
    referenceUris?: readonly string[], referenceBytes?: readonly Uint8Array[]): Promise<SignatureWasmInspection>
  inspect_signature_certificates(bytes: Uint8Array, context: WasmTaskControl): Promise<SignatureWasmInspection>
  inspect_signature_crl(bytes: Uint8Array, context: WasmTaskControl, serials: readonly string[]): Promise<SignatureWasmInspection>
  inspect_signature_ocsp(bytes: Uint8Array, context: WasmTaskControl): Promise<SignatureWasmInspection>
  create_signature_ocsp_query(context: WasmTaskControl, query: { issuerNameHash: string; issuerKeyHash: string; serialNumber: string; nonce: string }): SignatureWasmInspection
  inspect_signature_timestamp(token: Uint8Array, signedXml: Uint8Array, context: WasmTaskControl, prehashed?: boolean,
    certificates?: readonly Uint8Array[]): Promise<SignatureWasmInspection>
  decode_signature_private_key(bytes: Uint8Array, password: Uint8Array, context: WasmTaskControl): Promise<SignatureWasmPrivateKey>
  decode_signature_pkcs12(bytes: Uint8Array, password: Uint8Array, context: WasmTaskControl): Promise<SignatureWasmPkcs12>
  prepare_package_signature(bytes: Uint8Array, certificates: Uint8Array, context: WasmTaskControl,
    options: { signingTime: string; purpose: string; setupId: string; signatureAlgorithm?: string; timestamped?: boolean }): Promise<SignatureWasmPreparation>
  prepare_package_archive_timestamp_with_references(bytes: Uint8Array, nonce: Uint8Array, context: WasmTaskControl,
    options: { partName: string; evidence?: readonly SignatureWasmArchiveEvidence[] },
    sources?: readonly Uint8Array[], referenceUris?: readonly string[], referenceBytes?: readonly Uint8Array[]): Promise<SignatureWasmArchivePreparation>
  remove_package_signatures(bytes: Uint8Array, context: WasmTaskControl, options: { partNames: string[] | null }): Promise<WriterWasmResult>
}
export interface LoadedWasmModule<T> { module: T; memory: WebAssembly.Memory }

export function isParserWasmModule(value: unknown): value is ParserWasmModule {
  return isWasmRecord(value) && typeof value.default === 'function'
    && typeof value.parser_protocol_version === 'function' && typeof value.parse_office === 'function'
    && typeof value.normalize_document_snapshot === 'function'
}
export function isWriterWasmModule(value: unknown): value is WriterWasmModule {
  return isWasmRecord(value) && typeof value.default === 'function'
    && typeof value.writer_protocol_version === 'function' && typeof value.writer_formats === 'function' && typeof value.write_office_utf8 === 'function'
    && typeof value.create_pdf_writer_utf8 === 'function'
    && typeof value.inspect_package_signatures_with_references === 'function' && typeof value.inspect_signature_certificates === 'function'
    && typeof value.inspect_signature_crl === 'function' && typeof value.inspect_signature_timestamp === 'function'
    && typeof value.inspect_signature_ocsp === 'function' && typeof value.create_signature_ocsp_query === 'function'
    && typeof value.prepare_package_signature === 'function' && typeof value.remove_package_signatures === 'function'
    && typeof value.prepare_package_archive_timestamp_with_references === 'function'
    && typeof value.decode_signature_private_key === 'function'
    && typeof value.decode_signature_pkcs12 === 'function'
}
export function isSignatureWasmInspection(value: unknown): value is SignatureWasmInspection {
  return isWasmRecord(value) && typeof value.copy_material === 'function'
    && typeof value.metadata === 'function' && typeof value.free === 'function'
}
export function isSignatureWasmPreparation(value: unknown): value is SignatureWasmPreparation {
  return isSignatureWasmInspection(value) && isWasmRecord(value) && typeof value.finish_signature === 'function'
    && typeof value.create_timestamp_request === 'function' && typeof value.finish_timestamped_signature === 'function'
}
export function isSignatureWasmArchivePreparation(value: unknown): value is SignatureWasmArchivePreparation {
  return isWasmRecord(value) && typeof value.retained_bytes === 'function' && typeof value.copy_request === 'function'
    && typeof value.finish_archive_timestamp === 'function' && typeof value.free === 'function'
}
export function isWriterWasmResult(value: unknown): value is WriterWasmResult {
  return isWasmRecord(value) && typeof value.copy_bytes === 'function'
    && typeof value.metadata === 'function' && typeof value.free === 'function'
}

async function importWasmModule(moduleUrl: string, domain: string): Promise<unknown> {
  try { return await import(/* @vite-ignore */ moduleUrl) }
  catch (error) { throw new WasmProtocolError('WASM_LOAD_FAILED', domain + ' WASM 加载失败，请先构建匹配的新产物',
    error instanceof Error ? error.message : String(error)) }
}
export async function initializeParserWasm(value: unknown): Promise<LoadedWasmModule<ParserWasmModule>> {
  if (!isParserWasmModule(value)) throw new WasmProtocolError('WASM_API_MISSING', '解析器缺少协议 2 接口，请执行 build:wasm')
  const memory = requireWasmMemory(await value.default())
  assertWasmProtocol(value.parser_protocol_version(), '解析器')
  return { module: value, memory }
}
export async function initializeWriterWasm(value: unknown): Promise<LoadedWasmModule<WriterWasmModule>> {
  if (!isWriterWasmModule(value)) throw new WasmProtocolError('WASM_API_MISSING', '写出器缺少协议 2 接口，请执行 build:writer')
  const memory = requireWasmMemory(await value.default())
  assertWasmProtocol(value.writer_protocol_version(), '写出器')
  const formats = value.writer_formats()
  if (!Array.isArray(formats) || ['xlsx', 'csv', 'tsv', 'docx', 'pdf'].some(format => !formats.includes(format))) {
    throw new WasmProtocolError('WASM_API_MISSING', '写出器缺少 XLSX/CSV/TSV/DOCX/PDF 格式能力，请使用匹配的新产物')
  }
  return { module: value, memory }
}
export async function loadParserWasm(moduleUrl: string): Promise<LoadedWasmModule<ParserWasmModule>> {
  return initializeParserWasm(await importWasmModule(moduleUrl, '解析器'))
}
export async function loadWriterWasm(moduleUrl: string): Promise<LoadedWasmModule<WriterWasmModule>> {
  return initializeWriterWasm(await importWasmModule(moduleUrl, '写出器'))
}
