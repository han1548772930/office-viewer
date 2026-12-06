import type { OfficeStudio } from '../../api/office-studio.ts'
import type { DocumentModel, WorkbookModel } from '../../domain/model.ts'
import type { ExportOptions } from '../../services/exportService.ts'
import { officePackageBytes, officePackageSha256, officeSignatureContentEquivalent } from './office-signature-source.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

/** A serialized fingerprint alone is never accepted as proof that a signed
 * package contains the model currently displayed by the editor. */
export async function checkedOfficeSignaturePackage(studio: OfficeStudio, model: WorkbookModel | DocumentModel,
  options: Pick<ExportOptions, 'signal' | 'timeoutMs' | 'budget'>, assertCurrent: () => void): Promise<Uint8Array<ArrayBuffer>> {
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
      || !officeSignatureContentEquivalent(model, imported.model)) {
      throw new OfficeSignatureError('SIGNATURE_MODEL_MISMATCH', '当前作者内容与重新解析的签名原包不一致，不能保留该数字签名。')
    }
    return bytes
  } finally { parser.dispose() }
}
