import {
  isWasmRecord, readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult,
  requireWasmMemory, requireWasmTaskControl, serializeWasmError, WasmProtocolError,
} from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { contentObjectId, isPdfContentImageFormat, type PdfContentImageFormat } from './pdf-content-object-model.ts'
import { createPdfImagePreparationMetrics, preparePdfNativeImage, type PreparedPdfNativeImage } from './pdf-image-browser-preparation.ts'
import { pdfCertificatePins, verifyNativePdfSignatureRecords, type PdfNativeSignatureReport } from './pdf-signature-verification.ts'

const scope = self as unknown as {
  onmessage: ((event: MessageEvent<unknown>) => void) | null
  postMessage(message: unknown, transfer?: Transferable[]): void
}

interface NativePdfWasm {
  default(): Promise<unknown>
  layout_native_pdf_content(context: WasmTaskControl, input: unknown): Promise<unknown>
  inspect_native_pdf(context: WasmTaskControl, bytes: Uint8Array, password?: Uint8Array): Promise<unknown>
  inspect_native_pdf_signatures(context: WasmTaskControl, bytes: Uint8Array, password?: Uint8Array): Promise<unknown>
  inspect_native_pdf_signature_paths(context: WasmTaskControl, bytes: Uint8Array, password?: Uint8Array, supplemental?: Uint8Array): Promise<unknown>
  inspect_native_pdf_image(context: WasmTaskControl, bytes: Uint8Array, format: unknown): Promise<unknown>
  read_native_pdf_object_image(context: WasmTaskControl, bytes: Uint8Array, request: unknown, password?: Uint8Array): Promise<unknown>
  write_native_pdf(context: WasmTaskControl, bytes: Uint8Array | undefined, plan: unknown,
    images?: Uint8Array, manifest?: unknown, password?: Uint8Array, extraction?: boolean): Promise<unknown>
  transform_native_pdf(context: WasmTaskControl, bytes: Uint8Array | undefined, plan: unknown, operation: unknown,
    images?: Uint8Array, manifest?: unknown, password?: Uint8Array, openingCredential?: Uint8Array, ownerCredential?: Uint8Array): Promise<unknown>
  download_native_pdf(context: WasmTaskControl, bytes: Uint8Array | undefined, plan: unknown, output: unknown,
    images?: Uint8Array, manifest?: unknown, password?: Uint8Array): Promise<unknown>
  merge_native_pdf(context: WasmTaskControl, bytes: Uint8Array | undefined, plan: unknown,
    additions: Uint8Array[], index: number, images?: Uint8Array, manifest?: unknown, password?: Uint8Array): Promise<unknown>
  copy_native_pdf(context: WasmTaskControl, bytes: Uint8Array | undefined, plan: unknown,
    index: number, images?: Uint8Array, manifest?: unknown, password?: Uint8Array): Promise<unknown>
  render_native_pdf_page(context: WasmTaskControl, bytes: Uint8Array | undefined, input: unknown,
    images?: Uint8Array, manifest?: unknown, password?: Uint8Array): Promise<unknown>
  render_retained_native_pdf_page?(context: WasmTaskControl, bytes: Uint8Array | undefined, input: unknown,
    key: string, byteLength: number): Promise<unknown>
  read_retained_native_pdf_text?(context: WasmTaskControl, bytes: Uint8Array | undefined, input: unknown,
    key: string, byteLength: number): Promise<unknown>
  clear_native_pdf_source?(): void
  search_native_pdf(context: WasmTaskControl, bytes: Uint8Array | undefined, input: unknown,
    images?: Uint8Array, manifest?: unknown, password?: Uint8Array): Promise<unknown>
  read_native_pdf_text(context: WasmTaskControl, bytes: Uint8Array | undefined, input: unknown,
    images?: Uint8Array, manifest?: unknown, password?: Uint8Array): Promise<unknown>
  validate_native_pdf_text_edits(context: WasmTaskControl, bytes: Uint8Array | undefined, pages: unknown, password?: Uint8Array): Promise<unknown>
}

let busy = false
let session: { moduleUrl: string; wasm: NativePdfWasm; memory: WebAssembly.Memory } | undefined
let retainedSource: { unitId: string; key: string; size: number } | undefined

function clearRetainedSource(): void {
  retainedSource = undefined
  session?.wasm.clear_native_pdf_source?.()
}

async function nativeSession(moduleUrl: string): Promise<NonNullable<typeof session>> {
  if (session?.moduleUrl === moduleUrl) return session
  clearRetainedSource()
  const wasm = await import(/* @vite-ignore */ moduleUrl) as NativePdfWasm
  const memory = requireWasmMemory(await wasm.default())
  session = { moduleUrl, wasm, memory }
  return session
}

function canRetainRenderSource(input: unknown): boolean {
  if (!isWasmRecord(input) || !isWasmRecord(input.page)) return false
  const page = input.page
  const hasEdits = (value: unknown) => Array.isArray(value) && value.length > 0
  return typeof page.sourceIndex === 'number' && page.contentObjects === undefined && !hasEdits(page.textEdits)
    && (input.includeAnnotations === false || !page.elementStack && !hasEdits(page.links) && !hasEdits(page.removeLinkOrdinals)
      && !hasEdits(page.annotations) && !hasEdits(page.removeAnnotationOrdinals) && !hasEdits(page.annotationOrder) && !hasEdits(page.formValues))
}

function passwordInput(value: unknown): Uint8Array | undefined {
  if (value === undefined) return undefined
  if (!(value instanceof Uint8Array) || !(value.buffer instanceof ArrayBuffer) || value.byteOffset !== 0
    || value.byteLength !== value.buffer.byteLength || value.byteLength > 127) {
    throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF password input.')
  }
  return value
}

interface InputImage {
  id: string
  format: PdfContentImageFormat
  blob: Blob
}

function imageInputs(value: unknown): readonly InputImage[] {
  if (value === undefined) return []
  if (!Array.isArray(value) || value.length > 8192) throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF image resources.')
  const ids = new Set<string>()
  let bytes = 0
  return value.map(image => {
    if (!isWasmRecord(image) || typeof image.id !== 'string' || !image.id.trim() || image.id.length > 256 || ids.has(image.id)
      || !isPdfContentImageFormat(image.format) || !(image.blob instanceof Blob) || !image.blob.size) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF image resource.')
    }
    ids.add(image.id)
    bytes += image.blob.size
    if (bytes > 16 * 1024 * 1024) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF image resources exceed the job budget.')
    return { id: image.id, format: image.format, blob: image.blob }
  })
}

scope.onmessage = ({ data }) => {
  // Admission remains serial. Termination cancels the complete native job;
  // a successful reply explicitly permits a bounded idle session to be reused.
  if (busy) {
    scope.postMessage({ context: isWasmRecord(data) ? data.context : undefined,
      error: serializeWasmError(new WasmProtocolError('PDF_WORKER_BUSY', 'PDF Worker already has an active task.'),
        { code: 'PDF_WORKER_BUSY', message: 'PDF Worker already has an active task.' }) })
    return
  }
  busy = true
  let context: WasmTaskControl | undefined
  const secrets: Uint8Array[] = []
  void (async () => {
    if (!isWasmRecord(data) || typeof data.moduleUrl !== 'string') throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF Worker request.')
    if (retainedSource && data.type !== 'render' && data.type !== 'text') clearRetainedSource()
    const transform = data.type === 'prepareSignature' ? { type: 'prepareSignature' }
      : data.type === 'sanitize' ? { type: 'sanitize', flags: data.flags }
      : data.type === 'frame' ? { type: 'frame', edit: data.edit }
        : data.type === 'metadata' ? { type: 'metadata', patch: data.patch }
          : data.type === 'formDesign' ? { type: 'formDesign', design: data.design }
            : data.type === 'outline' ? { type: 'outline', edits: data.edits }
              : data.type === 'redact' || data.type === 'ocr' ? { type: data.type, pages: data.pages }
                : data.type === 'protection' ? { type: 'protection', permissions: data.permissions, remove: data.remove } : null
    const password = passwordInput(data.sourcePassword)
    const opening = data.type === 'protection' ? passwordInput(data.openingCredential) : undefined
    const owner = data.type === 'protection' ? passwordInput(data.ownerCredential) : undefined
    for (const value of [password, opening, owner]) if (value) secrets.push(value)
    const objectImage = data.type === 'readObjectImage'
    const signatures = data.type === 'signatures'
    const authorityPins = signatures ? pdfCertificatePins(data.authorityPins) : []
    const supplemental = signatures ? data.supplemental : undefined
    if (supplemental !== undefined && (!(supplemental instanceof Blob) || !supplemental.size
      || supplemental.size > 256 * 1024 || !authorityPins.length)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF certificate input.')
    }
    const certificateBytes = supplemental?.size ?? 0
    const kind = data.type === 'inspect' || data.type === 'inspectImage' || objectImage || signatures ? 'parse'
      : data.type === 'write' || data.type === 'merge' || data.type === 'copyPage' || data.type === 'download' || transform ? 'export'
      : data.type === 'render' || data.type === 'contentLayout' || data.type === 'contentAutoFitLayout' ? 'layout' : data.type === 'search' || data.type === 'text' || data.type === 'replace' ? 'documentSearch' : undefined
    if (!kind) throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF Worker operation.')
    const request = requireWasmTaskControl(data.context, kind)
    context = request
    const source = data.source
    if ((source !== null && !(source instanceof Blob)) || (kind === 'parse' && source === null)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid source PDF.')
    }
    if (objectImage && (typeof data.sourceIndex !== 'number' || !Number.isSafeInteger(data.sourceIndex)
      || data.sourceIndex < 0 || data.sourceIndex >= 4000 || !contentObjectId(data.objectId))) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid authored PDF image request.')
    }
    const started = performance.now()
    const inputLimit = Math.min(request.budget.maxInputBytes, Math.floor(request.budget.maxWorkingBytes / 6))
    if (source !== null && (!source.size || source.size > inputLimit)) {
      throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'Source PDF exceeds the job budget.')
    }
    if ((data.type === 'write' || data.type === 'merge' || data.type === 'copyPage' || data.type === 'download' || transform)
      && (!Array.isArray(data.plan) || data.plan.length < 1 || data.plan.length > 4000)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF page plan.')
    }
    if (data.type === 'copyPage' && (!Array.isArray(data.plan) || data.plan.length >= 4000
      || typeof data.index !== 'number' || !Number.isSafeInteger(data.index) || data.index < 0 || data.index >= data.plan.length)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF copy page.')
    }
    if (data.type === 'search' && (!isWasmRecord(data.input) || !Array.isArray(data.input.pages) || data.input.pages.length > 4000)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF search request.')
    }
    if (data.type === 'replace' && (!Array.isArray(data.pages) || data.pages.length < 1 || data.pages.length > 4000)) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF replacement request.')
    }
    const additions = data.type === 'merge' ? data.additions : []
    if (!Array.isArray(additions) || data.type === 'merge' && (additions.length < 1 || additions.length > 32
      || typeof data.index !== 'number' || !Number.isSafeInteger(data.index) || data.index < 0
      || !Array.isArray(data.plan) || data.index > data.plan.length
      || additions.some(file => !(file instanceof Blob) || file.size === 0))) {
      throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF merge request.')
    }
    const images = imageInputs(data.images)
    if (signatures && images.length) throw new WasmProtocolError('PDF_INVALID', 'Signature verification requires the original PDF bytes.')
    const imageBytes = images.reduce((total, image) => total + image.blob.size, 0)
    const totalInput = certificateBytes + (source?.size ?? 0) + (additions as Blob[]).reduce((bytes, file) => bytes + file.size, 0) + imageBytes
    if (totalInput > inputLimit) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'PDF merge inputs exceed the job budget.')
    const imagePreparation = createPdfImagePreparationMetrics()
    let nativeSource = source, sourceFormat = data.format, preparedSource: PreparedPdfNativeImage | undefined
    if (data.type === 'inspectImage') {
      if (!source || !isPdfContentImageFormat(sourceFormat)) throw new WasmProtocolError('PDF_INVALID', 'Invalid PDF image format.')
      preparedSource = await preparePdfNativeImage(source, sourceFormat, request.budget, imagePreparation)
      nativeSource = preparedSource.blob; sourceFormat = preparedSource.format
    }
    // Decode one resource at a time before instantiating WASM. Original media
    // stays in the document; a native job only receives JPEG/PNG bytes.
    const nativeImages: Array<{ id: string; format: 'jpeg' | 'png'; blob: Blob }> = []
    let nativeImageBytes = 0
    for (const image of images) {
      const prepared = await preparePdfNativeImage(image.blob, image.format, request.budget, imagePreparation)
      nativeImageBytes += prepared.blob.size
      if (nativeImageBytes > Math.min(16 * 1024 * 1024, Math.floor(request.budget.maxWorkingBytes / 8))) {
        throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'Prepared PDF image resources exceed the job budget.')
      }
      nativeImages.push({ id: image.id, format: prepared.format, blob: prepared.blob })
    }
    const nativeInputBytes = certificateBytes + (nativeSource?.size ?? 0) + (additions as Blob[]).reduce((bytes, file) => bytes + file.size, 0) + nativeImageBytes
    if (nativeInputBytes > inputLimit) throw new WasmProtocolError('WASM_MEMORY_LIMIT', 'Prepared PDF inputs exceed the job budget.')
    const { wasm, memory } = await nativeSession(data.moduleUrl)
    if (typeof wasm.inspect_native_pdf !== 'function' || typeof wasm.inspect_native_pdf_image !== 'function'
      || typeof wasm.write_native_pdf !== 'function' || typeof wasm.merge_native_pdf !== 'function'
      || typeof wasm.copy_native_pdf !== 'function'
      || typeof wasm.render_native_pdf_page !== 'function' || typeof wasm.search_native_pdf !== 'function'
      || typeof wasm.read_native_pdf_text !== 'function' || typeof wasm.validate_native_pdf_text_edits !== 'function'
      || signatures && typeof wasm.inspect_native_pdf_signatures !== 'function'
      || authorityPins.length > 0 && typeof wasm.inspect_native_pdf_signature_paths !== 'function'
      || objectImage && typeof wasm.read_native_pdf_object_image !== 'function'
      || transform && typeof wasm.transform_native_pdf !== 'function'
      || data.type === 'download' && typeof wasm.download_native_pdf !== 'function') {
      throw new WasmProtocolError('WASM_API_MISSING', 'The native PDF module is incompatible.')
    }
    if ((data.type === 'contentLayout' || data.type === 'contentAutoFitLayout') && typeof wasm.layout_native_pdf_content !== 'function') {
      throw new WasmProtocolError('WASM_API_MISSING', 'The PDF content layout module is incompatible.')
    }
    const key = data.retainedSourceKey
    const size = nativeSource?.size ?? 0
    const retainedOperation = data.type === 'render' && canRetainRenderSource(data.input) ? wasm.render_retained_native_pdf_page
      : data.type === 'text' && isWasmRecord(data.page) && data.page.plan === undefined ? wasm.read_retained_native_pdf_text : undefined
    const cachedSource = typeof key === 'string' && key.length > 0 && key.length <= 64
      && size > 0 && images.length === 0 && !password
      && memory.buffer.byteLength <= Math.min(request.budget.maxWorkingBytes, 256 * 1024 * 1024)
      && typeof wasm.clear_native_pdf_source === 'function' && typeof retainedOperation === 'function'
      ? { key, size, unitId: request.unitId, run: retainedOperation } : undefined
    const warmSource = !!cachedSource && !!retainedSource && retainedSource.unitId === cachedSource.unitId
      && retainedSource.key === cachedSource.key && retainedSource.size === cachedSource.size
    if (retainedSource && !warmSource) clearRetainedSource()
    const sourceBytes = nativeSource === null || warmSource ? undefined : new Uint8Array(await nativeSource.arrayBuffer())
    if (sourceBytes) { imagePreparation.nativeBufferReads++; imagePreparation.nativeBufferReadBytes += sourceBytes.byteLength }
    const certificateBuffer = supplemental ? new Uint8Array(await supplemental.arrayBuffer()) : undefined
    if (certificateBuffer) {
      imagePreparation.nativeBufferReads++
      imagePreparation.nativeBufferReadBytes += certificateBuffer.byteLength
    }
    const addedBytes: Uint8Array[] = []
    for (const file of additions as Blob[]) {
      const bytes = new Uint8Array(await file.arrayBuffer())
      imagePreparation.nativeBufferReads++; imagePreparation.nativeBufferReadBytes += bytes.byteLength
      addedBytes.push(bytes)
    }
    let packed: Uint8Array | undefined
    let manifest: { id: string; format: 'jpeg' | 'png'; offset: number; length: number }[] | undefined
    if (nativeImages.length) {
      let offset = 0
      manifest = nativeImages.map(({ id, format, blob }) => {
        const entry = { id, format, offset, length: blob.size }
        offset += blob.size
        return entry
      })
      packed = new Uint8Array(await new Blob(nativeImages.map(image => image.blob)).arrayBuffer())
      imagePreparation.nativeBufferReads++; imagePreparation.nativeBufferReadBytes += packed.byteLength
      if (packed.byteLength !== nativeImageBytes) throw new WasmProtocolError('PDF_INVALID', 'PDF image resource length changed.')
    }
    const value = cachedSource ? await cachedSource.run(request, sourceBytes, data.type === 'text' ? data.page : data.input, cachedSource.key, cachedSource.size)
      : data.type === 'contentLayout' || data.type === 'contentAutoFitLayout' ? await wasm.layout_native_pdf_content(request, data.input)
      : data.type === 'inspect' ? await wasm.inspect_native_pdf(request, sourceBytes!, password)
      : authorityPins.length > 0 ? await wasm.inspect_native_pdf_signature_paths(request, sourceBytes!, password, certificateBuffer)
      : signatures ? await wasm.inspect_native_pdf_signatures(request, sourceBytes!, password)
      : data.type === 'inspectImage' ? await wasm.inspect_native_pdf_image(request, sourceBytes!, sourceFormat)
      : objectImage ? await wasm.read_native_pdf_object_image(request, sourceBytes!, { sourceIndex: data.sourceIndex, objectId: data.objectId }, password)
      : data.type === 'write' ? await wasm.write_native_pdf(request, sourceBytes, data.plan, packed, manifest, password, data.extraction === true)
        : data.type === 'download' ? await wasm.download_native_pdf(request, sourceBytes, data.plan, data.output, packed, manifest, password)
        : transform ? await wasm.transform_native_pdf(request, sourceBytes, data.plan, transform, packed, manifest, password, opening, owner)
        : data.type === 'merge' ? await wasm.merge_native_pdf(request, sourceBytes, data.plan, addedBytes, data.index as number, packed, manifest, password)
         : data.type === 'copyPage' ? await wasm.copy_native_pdf(request, sourceBytes, data.plan, data.index as number, packed, manifest, password)
        : data.type === 'search' ? await wasm.search_native_pdf(request, sourceBytes, data.input, packed, manifest, password)
          : data.type === 'text' ? await wasm.read_native_pdf_text(request, sourceBytes, data.page, packed, manifest, password)
            : data.type === 'replace' ? await wasm.validate_native_pdf_text_edits(request, sourceBytes, data.pages, password)
              : await wasm.render_native_pdf_page(request, sourceBytes, data.input, packed, manifest, password)
    const reply = requireMatchingWasmResult(value, request)
    if (preparedSource?.width !== undefined && (reply.width !== preparedSource.width || reply.height !== preparedSource.height)) {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Native PDF image dimensions differ from the prepared image.')
    }
    const boundary = readBoundaryCopyStats(reply.transfer)
    const output = reply.bytes
    let buffer: ArrayBuffer | undefined
    let signatureReports: readonly PdfNativeSignatureReport[] | undefined
    if (signatures) {
      let proof = new Uint8Array(0)
      if (output !== undefined) {
        if (!(output instanceof Uint8Array) || !output.byteLength || output.byteLength > Math.min(2 * 1024 * 1024, request.budget.maxOutputBytes)
          || boundary.outputCopies !== 1 || boundary.outputBytes !== output.byteLength) {
          throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF signature proof buffer.')
        }
        proof = new Uint8Array(requireIndependentOutput(output, memory))
      } else if (boundary.outputCopies || boundary.outputBytes) {
        throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF signature proof accounting.')
      }
      signatureReports = await verifyNativePdfSignatureRecords(reply.signatures, proof, sourceBytes!.byteLength, globalThis.crypto?.subtle, authorityPins)
    } else if (data.type === 'render' && isWasmRecord(data.input) && data.input.boundsOnly === true) {
      if (output !== undefined || boundary.outputCopies || boundary.outputBytes || !Array.isArray(reply.paintedBounds)
        || ![0, 4].includes(reply.paintedBounds.length)) {
        throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF painted bounds response.')
      }
    } else if (data.type === 'write' || data.type === 'render' || data.type === 'merge' || data.type === 'copyPage' || data.type === 'download' || objectImage || transform) {
      const emptyText = data.type === 'download' && isWasmRecord(data.output) && data.output.format === 'txt'
      if (!(output instanceof Uint8Array) || !output.byteLength && !emptyText || output.byteLength > request.budget.maxOutputBytes
        || boundary.outputCopies !== 1 || boundary.outputBytes !== output.byteLength) {
        throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF output bytes.')
      }
      buffer = requireIndependentOutput(output, memory)
    } else if (boundary.outputCopies !== 0 || boundary.outputBytes !== 0) {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF structured result.')
    }
    const secretBytes = secrets.reduce((count, secret) => count + secret.byteLength, 0)
    if (boundary.inputCopies !== (sourceBytes ? 1 : 0) + addedBytes.length + (certificateBuffer ? 1 : 0) + (packed ? 1 : 0) + secrets.length
      || boundary.inputBytes !== nativeInputBytes - (warmSource ? size : 0) + secretBytes) {
      throw new WasmProtocolError('WASM_PROTOCOL_MISMATCH', 'Invalid PDF input copy count.')
    }
    if (cachedSource) retainedSource = { unitId: cachedSource.unitId, key: cachedSource.key, size: cachedSource.size }
    const metrics = {
      elapsedMs: performance.now() - started,
      boundary,
      ...(imagePreparation.browserDecodes || imagePreparation.nativeBufferReads ? { imagePreparation } : {}),
      // A Blob reference crosses the input boundary. Only the output has a byte transfer.
      transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: buffer ? 1 : 0,
        outputBytes: buffer?.byteLength ?? 0, structuredResultMessages: 1 },
    }
    scope.postMessage({ context, pages: reply.pages, information: reply.information, outline: reply.outline, links: reply.links,
      annotations: reply.annotations, fields: reply.fields, formSubmission: reply.formSubmission, contentObjects: reply.contentObjects, search: reply.search,
      spans: reply.spans, records: reply.records, autoFit: reply.autoFit, replacements: reply.replacements, warnings: reply.warnings, bytes: signatures ? undefined : output, signatures: signatureReports,
      signatureStart: reply.signatureStart, paintedBounds: reply.paintedBounds, width: reply.width, height: reply.height, format: reply.format, metrics,
      reusable: memory.buffer.byteLength <= Math.min(request.budget.maxWorkingBytes, 256 * 1024 * 1024) }, buffer ? [buffer] : [])
  })().catch(error => {
    clearRetainedSource()
    scope.postMessage({ context, error: serializeWasmError(error, { code: 'PDF_FAILED', message: 'PDF processing failed.' }) })
  }).finally(() => { for (const secret of secrets) secret.fill(0); busy = false })
}
