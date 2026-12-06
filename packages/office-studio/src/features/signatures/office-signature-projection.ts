import type { OfficeStudio } from '../../api/office-studio.ts'
import type { DocumentModel, WorkbookModel } from '../../domain/model.ts'
import { documentFromInput, workbookFromInput } from '../../api/model-utils.ts'
import type { ExportOptions } from '../../services/exportService.ts'
import type { WasmTaskMetrics } from '../../platform/wasm/task-protocol.ts'
import { officeSignatureContentEquivalent } from './office-signature-source.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

type Model = WorkbookModel | DocumentModel
const normalized = (model: Model): Model => model.kind === 'workbook' ? workbookFromInput(model) : documentFromInput(model)

/** Native import adds identities, defaults and source XML absent from a new
 * editor model. Compare its actual native projection through the same writer
 * and parser, never by deleting arbitrary author metadata from the comparison.
 * The original signed bytes remain the save output. Loss diagnostics reject
 * signing rather than hiding a writer limitation. */
export async function officeSignatureMatchesNativeModel(studio: OfficeStudio, model: Model, native: Model,
  format: 'xlsx' | 'docx' | 'xlsb', options: Pick<ExportOptions, 'signal' | 'timeoutMs' | 'budget'>,
  assertCurrent: () => void, onMetrics?: (metrics: WasmTaskMetrics) => void): Promise<boolean> {
  if (model.kind !== native.kind) return false
  if (officeSignatureContentEquivalent(normalized(model), normalized(native))) return true
  // XLSB has an original-package save path but no XLSB authoring writer.
  if (format === 'xlsb') return false
  const writer = studio.createWriterClient()
  const { nativeSignature: _source, ...author } = model
  let output
  try {
    assertCurrent()
    output = await writer.exportModel(model.kind, author as Model, { ...options, format,
      isCurrent: () => { assertCurrent(); return true } })
    assertCurrent()
    if (output.warnings.length) throw new OfficeSignatureError('SIGNATURE_PROJECTION_LOSS',
      `文件写出存在尚未解决的保真诊断，不能签名：${output.warnings.map(warning => warning.message).join('；')}`)
    onMetrics?.(output.metrics)
  } finally { writer.dispose() }
  const parser = studio.createParserClient()
  try {
    const parsed = await parser.parse({ name: `signature-projection.${format}`, size: output.bytes.byteLength,
      // This output has no other owner and can be transferred without a copy.
      arrayBuffer: async () => output.bytes.buffer as ArrayBuffer }, {
      ...options, unitId: model.id!, isCurrent: () => { assertCurrent(); return true },
    })
    assertCurrent()
    if (onMetrics) {
      if (!parsed.task) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名投影解析缺少实际计量。')
      onMetrics(parsed.task.metrics)
    }
    return parsed.format === format && parsed.kind === native.kind
      && officeSignatureContentEquivalent(normalized(parsed.model), normalized(native))
  } finally { parser.dispose() }
}

/** Sequential writer/parser tasks each retain their real boundary accounting. */
export function sumOfficeSignatureMetrics(current: WasmTaskMetrics | undefined, next: WasmTaskMetrics): WasmTaskMetrics {
  if (!current) return { ...next, boundary: { ...next.boundary }, transport: { ...next.transport },
    ...(next.encoding && { encoding: { ...next.encoding } }) }
  const result = { ...current, elapsedMs: current.elapsedMs + next.elapsedMs,
    boundary: { ...current.boundary }, transport: { ...current.transport } }
  for (const key of Object.keys(result.boundary) as (keyof WasmTaskMetrics['boundary'])[]) result.boundary[key] += next.boundary[key]
  for (const key of Object.keys(result.transport) as (keyof WasmTaskMetrics['transport'])[]) result.transport[key] += next.transport[key]
  if (current.encoding || next.encoding) result.encoding = {
    utf8Conversions: (current.encoding?.utf8Conversions ?? 0) + (next.encoding?.utf8Conversions ?? 0),
    utf8Bytes: (current.encoding?.utf8Bytes ?? 0) + (next.encoding?.utf8Bytes ?? 0),
  }
  return result
}
