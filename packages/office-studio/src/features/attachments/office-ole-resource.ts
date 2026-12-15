import type { DocumentModel, WorkbookModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { OFFICE_NATIVE_EMBED_SOURCE_KEY, OFFICE_OLE_DRAWING, OFFICE_OLE_PUBLIC_RESOURCE, OFFICE_OLE_RESOURCE, officeOleNameParts,
  OFFICE_OLE_MAX_BYTES, OfficeOleError, normalizeOfficeOleFile, normalizeOfficeOleResource, officeOleDirectoryEntryBytes, oleRecord, readOfficeOleOccurrence,
  type OfficeOleFile, type OfficeOleResource } from '../../domain/office-ole-attachment'
import { officeOleNativeMetadata } from './office-ole-carriers'
import { assertOfficeOlePublicResourceBytes, bindOfficeOlePublicObject, collectOfficeOleNativeFiles, officeOleRetainedPart,
  normalizeOfficeOlePublicObjects, publicOfficeOleObjects } from './office-ole-native'
import { ensureOfficeOlePublicCarrier } from './office-ole-public-carriers'

export type OfficeOleHostModel = DocumentModel | WorkbookModel
export function readOfficeOleResource(model: OfficeOleHostModel): OfficeOleResource {
  const value = model.metadata?.[OFFICE_OLE_RESOURCE]
  return value === undefined ? { version: 1, files: {} } : normalizeOfficeOleResource(value)
}
export function writeOfficeOleResource(model: OfficeOleHostModel, resource: OfficeOleResource): void {
  model.metadata = { ...model.metadata, [OFFICE_OLE_RESOURCE]: normalizeOfficeOleResource(resource) }
}
/** Native binary DTOs move to one host-owned file directory. Occurrences keep
 * their own names; their original OPC object/presentation closure remains intact. */
export function hydrateNativeOfficeOleAttachments(model: OfficeOleHostModel): void {
  const resource = readOfficeOleResource(model)
  let changed = false, bytes = 0, encoded = 24, count = 0
  for (const [id, file] of Object.entries(resource.files)) {
    bytes += file.size
    encoded += officeOleDirectoryEntryBytes(id, file)
    count++
  }
  const hydrate = (metadata: Record<string, unknown>) => {
    const source = oleRecord(metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY])
    if (!source || source.version !== 1) return
    const retain = () => {
      source.nativePackageOnly = true
      delete source.attachment
      const prior = readOfficeOleOccurrence(metadata)
      const part = officeOleRetainedPart(source)
      const compatible = part && prior?.fileName && officeOleNameParts(part.name).extension.toLowerCase()
        === officeOleNameParts(prior.fileName).extension.toLowerCase()
      if (prior || part) metadata[OFFICE_OLE_DRAWING] = { ...prior, version: 1, attachmentId: undefined,
        fileName: compatible ? prior?.fileName : part?.name ?? prior?.fileName, status: 'opaque' }
      ;(model.diagnostics ??= []).push({ code: 'OFFICE_NATIVE_ATTACHMENT_RETAINED', severity: 'warning',
        message: `嵌入对象 ${String(source.program ?? '')} 超出附件目录预算。原生对象随 Office 文件保留。${part ? '下载时提供原始部件 ' + part.name + '。' : ''}` })
    }
    if (source.nativePackageOnly === true) return retain()
    // Collect the extracted file and every dependency as a single transaction.
    // Keep the original closure untouched until all bytes fit in the directory.
    const pending: Record<string, OfficeOleFile> = Object.create(resource.files)
    const file = source.attachment === undefined ? undefined : normalizeOfficeOleFile(source.attachment)
    if (file) {
      const existing = resource.files[file.sha256]
      if (existing && (existing.size !== file.size || existing.dataBase64 !== undefined && file.dataBase64 !== existing.dataBase64)) {
        throw new OfficeOleError('OLE_FILE_CONFLICT', '同一附件哈希包含不同文件内容。')
      }
      pending[file.sha256] ??= file
    }
    const candidate = { ...source }
    collectOfficeOleNativeFiles({ [OFFICE_NATIVE_EMBED_SOURCE_KEY]: candidate }, pending)
    let nextBytes = bytes, nextEncoded = encoded, nextCount = count
    for (const [id, entry] of Object.entries(pending)) {
      const prior = resource.files[id]
      if (!prior) nextCount++
      nextBytes += entry.size - (prior?.size ?? 0)
      nextEncoded += officeOleDirectoryEntryBytes(id, entry) - (prior ? officeOleDirectoryEntryBytes(id, prior) : 0)
    }
    if (nextBytes > OFFICE_OLE_MAX_BYTES || nextEncoded > OFFICE_OLE_MAX_BYTES || nextCount > 10000) {
      const closure = oleRecord(source.package)
      if (!Array.isArray(closure?.parts) || !closure.parts.length || !closure.parts.every(part => typeof oleRecord(part)?.dataBase64 === 'string'))
        throw new OfficeOleError('OLE_RESOURCE_LIMIT', '附件资源超过预算且缺少原始 OPC 部件。')
      return retain()
    }
    bytes = nextBytes
    encoded = nextEncoded
    count = nextCount
    Object.assign(resource.files, pending)
    if (file) {
      metadata[OFFICE_OLE_DRAWING] = { ...(readOfficeOleOccurrence(metadata) ?? {}), version: 1,
        attachmentId: file.sha256, fileName: readOfficeOleOccurrence(metadata)?.fileName ?? file.name,
        status: source.extractionDiagnostic ? 'opaque' : 'ready' }
      delete source.attachment
    } else if (source.linkedTarget !== undefined && !readOfficeOleOccurrence(metadata)) {
      metadata[OFFICE_OLE_DRAWING] = { version: 1, status: 'external-unavailable' }
    }
    collectOfficeOleNativeFiles(metadata, resource.files, true)
    changed = true
  }
  for (const metadata of officeOleNativeMetadata(model)) hydrate(metadata)
  if (changed) writeOfficeOleResource(model, resource)
}
export function importOfficeOleResource(model: OfficeOleHostModel, resources: unknown): void {
  if (resources === undefined) return
  if (!Array.isArray(resources)) throw new OfficeOleError('OLE_INVALID_RESOURCE', '公开附件资源须为数组。')
  const entries = resources.filter(value => oleRecord(value)?.name === OFFICE_OLE_PUBLIC_RESOURCE)
  if (entries.length > 1) throw new OfficeOleError('OLE_INVALID_RESOURCE', '附件资源重复。')
  if (!entries.length) return
  const raw = oleRecord(entries[0])!.data
  if (typeof raw !== 'string' || new TextEncoder().encode(raw).byteLength > 50 * 1024 * 1024) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '公开附件资源文本无效或超过预算。')
  const decoded: unknown = JSON.parse(raw), resource = normalizeOfficeOleResource(decoded, model.id), candidate = cloneModel(model), prior = readOfficeOleResource(candidate)
  for (const [id, file] of Object.entries(resource.files)) {
    const existing = prior.files[id]
    if (existing && (existing.size !== file.size || existing.dataBase64 !== undefined && file.dataBase64 !== undefined && existing.dataBase64 !== file.dataBase64))
      throw new OfficeOleError('OLE_FILE_CONFLICT', '附件资源与已有文件不一致。')
    prior.files[id] = existing ? { ...existing, ...file, ...(existing.dataBase64 !== undefined && file.dataBase64 === undefined ? { dataBase64: existing.dataBase64 } : {}) } : file
  }
  const objects = normalizeOfficeOlePublicObjects(oleRecord(decoded)?.objects, prior)
  for (const object of Object.values(objects)) {
    const carrier = ensureOfficeOlePublicCarrier(candidate, object, prior)
    bindOfficeOlePublicObject(carrier, object, prior)
  }
  writeOfficeOleResource(candidate, prior)
  Object.assign(model, candidate)
}
export function writeOfficeOlePublicResources(model: OfficeOleHostModel, prior: Array<{ name: string; data: string }>): Array<{ name: string; data: string }> {
  const resource = readOfficeOleResource(model)
  const objects = publicOfficeOleObjects(model, resource)
  normalizeOfficeOleResource(resource)
  const files = Object.fromEntries(Object.entries(resource.files).map(([id, { dataBase64, attachment, ...file }]) => [id,
    { ...file, ...(dataBase64 !== undefined ? { data: dataBase64 } : {}), ...(attachment ? { attachment: {
      ...attachment, id: attachment.mediaId, name: file.name, mimeType: file.mimeType, sourceType: 'UUID', source: attachment.mediaId } } : {}) }]))
  return [...prior.filter(value => value.name !== OFFICE_OLE_PUBLIC_RESOURCE), ...(Object.keys(files).length || Object.keys(objects).length
    ? [{ name: OFFICE_OLE_PUBLIC_RESOURCE, data: assertOfficeOlePublicResourceBytes({ files, objects }) }] : [])]
}
export function mergeOfficeOleFiles(model: OfficeOleHostModel, files: Readonly<Record<string, OfficeOleFile>>): void {
  if (!Object.keys(files).length) return
  const resource = readOfficeOleResource(model)
  resource.files = mergeOfficeOleFileDirectory(resource.files, files)
  writeOfficeOleResource(model, resource)
}
/** Merge byte identities without replacing an already available portable file. */
export function mergeOfficeOleFileDirectory(prior: Readonly<Record<string, OfficeOleFile>>, incoming: unknown): Record<string, OfficeOleFile> {
  const files = normalizeOfficeOleResource({ version: 1, files: prior }).files
  for (const [id, file] of Object.entries(normalizeOfficeOleResource({ version: 1, files: incoming }).files)) {
    const existing = files[id]
    if (existing && (existing.size !== file.size || existing.dataBase64 !== undefined && file.dataBase64 !== undefined && existing.dataBase64 !== file.dataBase64)) {
      throw new OfficeOleError('OLE_FILE_CONFLICT', '复制附件的文件内容与目标资源冲突。')
    }
    files[id] = existing ? { ...existing, ...(file.dataBase64 !== undefined ? { dataBase64: file.dataBase64 } : {}) } : file
  }
  return normalizeOfficeOleResource({ version: 1, files }).files
}
