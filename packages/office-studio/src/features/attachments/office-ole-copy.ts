import { cloneModel } from '../../domain/serialization'
import { OfficeOleError, normalizeOfficeOleResource, oleRecord, readOfficeOleOccurrence,
  type OfficeOleFile } from '../../domain/office-ole-attachment'
import { collectOfficeOleNativeFiles } from './office-ole-native'
import { readOfficeOleResource, type OfficeOleHostModel } from './office-ole-resource'

export const OFFICE_OLE_CLIPBOARD_FILES = 'documentClipboardOleFiles'
export function officeOleCopyFileIds(metadata: Record<string, unknown>): Set<string> {
  const occurrence = readOfficeOleOccurrence(metadata), ids = new Set<string>()
  if (occurrence?.attachmentId) ids.add(occurrence.attachmentId)
  const source = oleRecord(metadata.officeNativeEmbeddedSource)
  for (const field of ['packageFileIds', 'legacyPackageFileIds']) for (const id of Object.values(oleRecord(source?.[field]) ?? {})) {
    if (typeof id !== 'string') throw new OfficeOleError('OLE_INVALID_REFERENCE', '复制附件的 OPC 文件引用无效。')
    ids.add(id)
  }
  return ids
}
/** Capture only the selected occurrence and its real native closure. */
export function captureOfficeOleCopyFiles(model: OfficeOleHostModel, metadata: Record<string, unknown>): Record<string, OfficeOleFile> {
  if (!readOfficeOleOccurrence(metadata)) return {}
  const resource = readOfficeOleResource(model)
  const detached = cloneModel(metadata)
  collectOfficeOleNativeFiles(detached, resource.files)
  const files: Record<string, OfficeOleFile> = Object.create(null)
  for (const id of officeOleCopyFileIds(detached)) {
    const file = resource.files[id]
    if (!file) throw new OfficeOleError('OLE_MISSING_BYTES', '复制的附件缺少原文件或 OPC 依赖。')
    files[id] = cloneModel(file)
  }
  return normalizeOfficeOleResource({ version: 1, files }).files
}
export function assertOfficeOleCopyFiles(metadata: Record<string, unknown>, input: unknown): Record<string, OfficeOleFile> {
  const files = normalizeOfficeOleResource({ version: 1, files: input ?? {} }).files
  for (const id of officeOleCopyFileIds(metadata)) if (!files[id]) throw new OfficeOleError('OLE_MISSING_BYTES', '附件剪贴板缺少实际文件依赖。')
  return files
}
