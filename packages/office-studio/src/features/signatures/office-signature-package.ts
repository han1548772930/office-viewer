import type { OfficeStudio } from '../../api/office-studio.ts'
import type { DocumentModel, WorkbookModel } from '../../domain/model.ts'
import type { ExportOptions } from '../../services/exportService.ts'
import type { ExportOutcome } from '../../parser/export-contracts.ts'
import type { WasmTaskMetrics } from '../../platform/wasm/task-protocol.ts'
import { createWasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { normalizeOfficeSignedPackageSource, officePackageBase64, officePackageBytes, officePackageSha256 } from './office-signature-source.ts'
import { officeSignatureMatchesNativeModel, sumOfficeSignatureMetrics } from './office-signature-projection.ts'
import type { OfficeSignedPackageSource } from './office-signature-source.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

/** A serialized fingerprint alone is never accepted as proof that a signed
 * package contains the model currently displayed by the editor. */
export async function checkedOfficeSignaturePackage(studio: OfficeStudio, model: WorkbookModel | DocumentModel,
  options: Pick<ExportOptions, 'signal' | 'timeoutMs' | 'budget'>, assertCurrent: () => void,
  onMetrics?: (metrics: WasmTaskMetrics) => void): Promise<Uint8Array<ArrayBuffer>> {
  const source = model.nativeSignature
  if (!source) throw new OfficeSignatureError('SIGNATURE_SOURCE_MISSING', '当前模型没有可校验的 Office 签名原包。')
  assertCurrent()
  const maximum = options.budget?.maxInputBytes ?? 128 * 1024 * 1024
  const bytes = officePackageBytes(source, maximum)
  if (bytes.byteLength * 6 > (options.budget?.maxWorkingBytes ?? 512 * 1024 * 1024)) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '签名原包和重解析来源超过工作预算。')
  const fingerprint = await officePackageSha256(bytes)
  assertCurrent()
  if (fingerprint !== source.packageSha256) throw new OfficeSignatureError('SIGNATURE_SOURCE_CHANGED', 'Office 签名原包与保存的摘要不一致。')
  const parser = studio.createParserClient()
  try {
    // Parser relinquishes its input buffer to its Worker. Preserve this original
    // owner for the subsequent signature task: one explicit file-sized copy.
    const imported = await parser.parse({ name: `signed-source.${source.format}`, size: bytes.byteLength, arrayBuffer: async () => bytes.slice().buffer }, {
      signal: options.signal, timeoutMs: options.timeoutMs, budget: options.budget, unitId: model.id!,
      baseRevision: model.kind === 'workbook' ? studio.getWorkbookModel(model.id!) ? studio.getWorkbookRevision(model.id!) : 0
        : studio.getDocumentModel(model.id!) ? studio.getDocumentRevision(model.id!) : 0,
      isCurrent: () => { assertCurrent(); return true },
    })
    assertCurrent()
    const actual = imported.model.nativeSignature
    if (model.kind !== imported.kind || imported.format !== source.format
      || actual && actual.packageSha256 !== fingerprint || source.partNames.length > 0 && !actual
      || JSON.stringify(actual?.partNames ?? []) !== JSON.stringify(source.partNames)
      || JSON.stringify(actual?.graphErrors ?? []) !== JSON.stringify(source.graphErrors)
      || !await officeSignatureMatchesNativeModel(studio, model, imported.model, source.format, options, assertCurrent, onMetrics)) {
      throw new OfficeSignatureError('SIGNATURE_MODEL_MISMATCH', '当前作者内容与重新解析的签名原包不一致，不能保留该数字签名。')
    }
    if (onMetrics) {
      if (!imported.task) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名来源解析缺少实际计量。')
      onMetrics(imported.task.metrics)
    }
    assertCurrent()
    return bytes
  } finally { parser.dispose() }
}

/** The output is the independently decoded original file, never a rewritten
 * ZIP with stale XML signatures. Parser transfer and its WASM copy remain
 * visible in the aggregate task metrics. */
export async function exportOfficeSignaturePackage(studio: OfficeStudio, model: WorkbookModel | DocumentModel,
  options: ExportOptions, assertCurrent: () => void): Promise<ExportOutcome> {
  const started = performance.now()
  const context = createWasmTaskControl('export', crypto.randomUUID(), model.id!, options.modelRevision ?? 0, options.budget)
  const check = () => {
    assertCurrent()
    if (options.isCurrent?.(context) === false) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名保存来源已改变。')
    assertCurrent()
  }
  check()
  options.onProgress?.({ stage: 'loading', message: '正在校验数字签名原始文件' })
  check()
  let metrics: WasmTaskMetrics | undefined
  const bytes = await checkedOfficeSignaturePackage(studio, model, options, check, value => { metrics = sumOfficeSignatureMetrics(metrics, value) })
  if (bytes.byteLength > context.budget.maxOutputBytes) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '签名原包超过输出预算。')
  if (!metrics) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名来源解析缺少实际计量。')
  options.onProgress?.({ stage: 'writing', message: '已保留数字签名原始文件' })
  check()
  return { bytes, warnings: [], context, metrics: { ...metrics, totalMs: performance.now() - started },
    sourcePreparation: { decodedBytes: bytes.byteLength, parserCopyBytes: bytes.byteLength, hashInputBytes: bytes.byteLength } }
}

/** A replaceable backend cannot publish a claimed digest or graph. Discover
 * those from its real output and check the author content before committing. */
export async function checkedOfficeSignatureOutput(studio: OfficeStudio, model: WorkbookModel | DocumentModel, bytes: Uint8Array,
  claimedDigest: string, claimedParts: readonly string[], options: Pick<ExportOptions, 'signal' | 'timeoutMs' | 'budget'>,
  assertCurrent: () => void): Promise<OfficeSignedPackageSource> {
  assertCurrent()
  const digest = await officePackageSha256(bytes)
  assertCurrent()
  if (digest !== claimedDigest) throw new OfficeSignatureError('SIGNATURE_SOURCE_CHANGED', '签名服务返回的文件与摘要不一致。')
  const format = model.nativeSignature?.format ?? (model.kind === 'workbook' ? 'xlsx' : 'docx')
  const parser = studio.createParserClient()
  try {
    const parsed = await parser.parse({ name: `signature-output.${format}`, size: bytes.byteLength, arrayBuffer: async () => bytes.slice().buffer as ArrayBuffer }, {
      ...options, unitId: model.id!, isCurrent: () => { assertCurrent(); return true },
    })
    assertCurrent()
    const graph = parsed.model.nativeSignature
    if (parsed.kind !== model.kind || parsed.format !== format || graph && graph.packageSha256 !== digest
      || JSON.stringify([...(graph?.partNames ?? [])].sort()) !== JSON.stringify([...claimedParts].sort())
      || !await officeSignatureMatchesNativeModel(studio, model, parsed.model, format, options, assertCurrent)) {
      throw new OfficeSignatureError('SIGNATURE_MODEL_MISMATCH', '签名服务返回的内容或签名列表与当前文档不一致。')
    }
    return normalizeOfficeSignedPackageSource({ version: 1, format, packageBase64: officePackageBase64(bytes), packageSha256: digest,
      partNames: graph?.partNames ?? [], graphErrors: graph?.graphErrors ?? [] }, options.budget?.maxInputBytes)
  } finally { parser.dispose() }
}
