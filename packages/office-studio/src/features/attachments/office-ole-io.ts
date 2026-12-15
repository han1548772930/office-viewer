import { OFFICE_OLE_MAX_BYTES, OFFICE_OLE_RESOURCE, OfficeOleError, normalizeOfficeOleFile, type OfficeOleAttachmentRef,
  type OfficeOleFile, type OfficeOleResource } from '../../domain/office-ole-attachment'
import { normalizeOfficeOleResource } from '../../domain/office-ole-attachment'
import { cloneModel } from '../../domain/serialization'
import type { DocumentModel, WorkbookModel } from '../../domain/model'
import { readOfficeOleResource, writeOfficeOleResource } from './office-ole-resource'
import { officeEmbeddedSnapshotModel, officeEmbedStoredAnchor, setOfficeEmbedStoredAnchor, writeOfficeEmbeddedSnapshotModel } from '../embedding/office-embed-storage'
import { readOfficeEmbedResource } from '../embedding/office-embed-model'
import { officeOleNativeMetadata } from './office-ole-carriers'
import { accountOfficeOleNativePackages, collectOfficeOleNativeFiles, restoreOfficeOleNativeBytes } from './office-ole-native'

export interface OfficeOleAttachmentIo {
  read(reference: OfficeOleAttachmentRef, signal?: AbortSignal): Promise<Uint8Array<ArrayBuffer>>
  upload(file: File, targetUnitId: string, signal?: AbortSignal): Promise<OfficeOleAttachmentRef>
}
export function officeOleBase64(bytes: Uint8Array): string {
  const chunks: string[] = []
  for (let offset = 0; offset < bytes.length; offset += 8192) chunks.push(String.fromCharCode(...bytes.subarray(offset, offset + 8192)))
  return btoa(chunks.join(''))
}
export async function officeOleDigest(bytes: Uint8Array<ArrayBuffer>): Promise<string> {
  if (!globalThis.crypto?.subtle) throw new OfficeOleError('OLE_HASH_UNAVAILABLE', '附件完整性校验需要浏览器 SHA-256 支持。')
  const hash = new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))
  return Array.from(hash, byte => byte.toString(16).padStart(2, '0')).join('')
}
export async function readOfficeOleFile(input: OfficeOleFile, io?: OfficeOleAttachmentIo, signal?: AbortSignal): Promise<Uint8Array<ArrayBuffer>> {
  signal?.throwIfAborted()
  const file = normalizeOfficeOleFile(input)
  let bytes: Uint8Array<ArrayBuffer>
  if (file.dataBase64 !== undefined) {
    bytes = new Uint8Array(file.size)
    let cursor = 0
    for (let offset = 0; offset < file.dataBase64.length; offset += 32768) {
      signal?.throwIfAborted()
      const binary = atob(file.dataBase64.slice(offset, offset + 32768))
      for (let index = 0; index < binary.length; index++) bytes[cursor++] = binary.charCodeAt(index)
    }
  } else if (file.attachment && io) {
    let abort: (() => void) | undefined
    try {
      bytes = await Promise.race([io.read(file.attachment, signal), new Promise<never>((_, reject) => {
        if (!signal) return
        abort = () => reject(new DOMException('附件读取已取消。', 'AbortError'))
        signal.addEventListener('abort', abort, { once: true }); if (signal.aborted) abort()
      })])
    } finally { if (signal && abort) signal.removeEventListener('abort', abort) }
  } else throw new OfficeOleError('OLE_READER_UNAVAILABLE', '附件读取服务不可用。')
  signal?.throwIfAborted()
  if (!(bytes instanceof Uint8Array) || bytes.byteLength !== file.size || bytes.byteLength > OFFICE_OLE_MAX_BYTES) throw new OfficeOleError('OLE_SIZE_MISMATCH', '附件原文件长度与记录不一致。')
  const digest = await officeOleDigest(bytes)
  signal?.throwIfAborted()
  if (digest !== file.sha256) throw new OfficeOleError('OLE_HASH_MISMATCH', '附件原文件与 SHA-256 不一致。')
  return bytes
}
/** Preparation is detached and sequential. No partial transport model is
 * returned after failure; an explicit target Unit is required for uploads. */
export async function prepareOfficeOleResource(resource: OfficeOleResource, mode: 'json' | 'unit', io?: OfficeOleAttachmentIo,
  targetUnitId?: string, signal?: AbortSignal): Promise<OfficeOleResource> {
  const candidate = normalizeOfficeOleResource(resource)
  if (mode === 'unit' && (!io || !targetUnitId)) throw new OfficeOleError('OLE_TARGET_REQUIRED', '在线附件保存需要明确目标文档和存储服务。')
  for (const file of Object.values(candidate.files)) {
    const bytes = await readOfficeOleFile(file, io, signal)
    if (mode === 'unit') {
      if (file.attachment?.unitId !== targetUnitId || file.dataBase64 !== undefined) {
        const reference = await io!.upload(new File([bytes], file.name, { type: file.mimeType }), targetUnitId!, signal)
        signal?.throwIfAborted()
        normalizeOfficeOleFile({ ...file, dataBase64: undefined, attachment: reference })
        if (reference.unitId !== targetUnitId) throw new OfficeOleError('OLE_TARGET_MISMATCH', '附件上传到了错误的目标文档。')
        file.attachment = reference
      }
      delete file.dataBase64
    } else { file.dataBase64 ??= officeOleBase64(bytes); delete file.attachment }
  }
  return normalizeOfficeOleResource(candidate)
}
/** Transport preparation walks real embedded snapshots once and preserves Unit
 * identities. Neither the live model nor its history is changed on failure. */
export async function visitOfficeOleModels(model: WorkbookModel | DocumentModel,
  visit: (model: WorkbookModel | DocumentModel, active: boolean) => Promise<void>, signal?: AbortSignal): Promise<void> {
  const path = new Set<string>()
  let depth = 0
  const prepare = async (current: WorkbookModel | DocumentModel, active: boolean): Promise<void> => {
    signal?.throwIfAborted()
    if (++depth > 32 || current.id && path.has(current.id)) throw new OfficeOleError('OLE_MODEL_CYCLE', '附件快照包含循环或超过嵌套预算。')
    if (current.id) path.add(current.id)
    await visit(current, active)
    for (const descriptor of Object.values(readOfficeEmbedResource(current).embeds)) {
      const anchor = officeEmbedStoredAnchor(current, descriptor)
      if (!anchor) continue
      for (const field of ['snapshot', 'originalSnapshot'] as const) {
        const snapshot = anchor[field]
        if (!snapshot) continue
        const child = officeEmbeddedSnapshotModel(snapshot)
        await prepare(child, active && field === 'snapshot')
        writeOfficeEmbeddedSnapshotModel(snapshot, child)
      }
      setOfficeEmbedStoredAnchor(current, descriptor, anchor)
    }
    if (current.id) path.delete(current.id)
    depth--
  }
  await prepare(model, true)
}
export async function prepareOfficeOleModel<T extends WorkbookModel | DocumentModel>(model: T, mode: 'json' | 'unit' | 'native',
  io?: OfficeOleAttachmentIo, targetUnitId?: string, signal?: AbortSignal): Promise<T> {
  const candidate = cloneModel(model), uploads = new Map<string, OfficeOleAttachmentRef>()
  const nativeBudget = { objects: 0, bytes: 0 }
  const sharedIo: OfficeOleAttachmentIo | undefined = io && {
    read: (reference, abort) => io.read(reference, abort),
    upload: async (file, unitId, abort) => {
      const bytes = new Uint8Array(await file.arrayBuffer()), digest = await officeOleDigest(bytes)
      abort?.throwIfAborted()
      const prior = uploads.get(digest)
      if (prior) return { ...prior }
      const reference = await io.upload(file, unitId, abort)
      abort?.throwIfAborted(); uploads.set(digest, { ...reference }); return reference
    },
  }
  await visitOfficeOleModels(candidate, async (current, active) => {
    const resource = readOfficeOleResource(current)
    for (const metadata of officeOleNativeMetadata(current)) collectOfficeOleNativeFiles(metadata, resource.files, mode === 'unit')
    if (Object.keys(resource.files).length) {
      const prepared = await prepareOfficeOleResource(resource, mode === 'native' ? 'json' : mode, sharedIo, targetUnitId, signal)
      writeOfficeOleResource(current, prepared)
      if (mode !== 'unit') restoreOfficeOleNativeBytes(current, prepared)
      // The native writer consumes OPC parts on the carriers. Embedded child
      // snapshots remain portable and keep their own file directory.
      if (mode === 'native' && current === candidate && current.metadata) delete current.metadata[OFFICE_OLE_RESOURCE]
    }
    if (mode === 'native') accountOfficeOleNativePackages(current, active ? nativeBudget : { objects: 0, bytes: 0 })
  }, signal)
  return candidate
}
