import type { OfficeStudio } from '../../api/office-studio'
import type { ImportedOfficeModel } from '../../parser/contracts'
import type { ImportOptions } from '../../services/wasmAdapter'
import { OFFICE_OLE_MAX_BYTES, OfficeOleError, officeOleOfficeType, type OfficeOleOnlineUnit } from '../../domain/office-ole-attachment'
import { officeServerPluginForUnit } from '../collaboration/office-server-plugin'
import type { OfficeServerPreparedMedia } from '../collaboration/office-server-client'
import { cloneSyncValue } from '../collaboration/office-server-protocol'
import { readOfficeOleFile, officeOleBase64, prepareOfficeOleModel, visitOfficeOleModels, type OfficeOleAttachmentIo } from './office-ole-io'
import { readOfficeOleResource, writeOfficeOleResource } from './office-ole-resource'
import type { OfficeOleConversionInput, OfficeOleConversionOptions } from './office-ole-runtime'
import { officeOleCarriers } from './office-ole-carriers'
import { collectOfficeOleNativeFiles } from './office-ole-native'

export function officeOleServerIo(studio: OfficeStudio, hostUnitId: string): OfficeOleAttachmentIo | undefined {
  const plugin = officeServerPluginForUnit(studio.authority, hostUnitId)
  return plugin ? { read: (reference, signal) => plugin.client.readMedia(reference, { signal }),
    upload: (file, targetUnitId, signal) => plugin.client.uploadMedia(file, targetUnitId, { signal }) } : undefined
}
interface Creation { unitId: string; attachmentId: string; owner: object; session: object; userId: string;
  created?: boolean; retainedBytes?: number; model?: ImportedOfficeModel['model']; media?: OfficeServerPreparedMedia[] }
const creations = new WeakMap<OfficeStudio, Map<string, Creation>>()
export function releaseOfficeOleCreations(studio: OfficeStudio, target?: { unitId: string; carrierId?: string }): void {
  const cache = creations.get(studio)
  if (!cache) return
  if (!target) { cache.clear(); creations.delete(studio); return }
  for (const id of cache.keys()) {
    const [unitId, carrierId] = JSON.parse(id) as [string, string]
    if (target.unitId === unitId && (target.carrierId === undefined || target.carrierId === carrierId)) cache.delete(id)
  }
}

/** The project's conversion policy keeps Office parsing in its existing
 * Worker/WASM. A single native transaction persists the resulting Unit and all
 * retained attachment bytes; pre-creation upload permissions stay unchanged. */
export async function convertOfficeOleToOnline(studio: OfficeStudio, input: OfficeOleConversionInput, options: OfficeOleConversionOptions,
  io: OfficeOleAttachmentIo | undefined, parse: (file: File, options: ImportOptions) => Promise<ImportedOfficeModel>): Promise<OfficeOleOnlineUnit> {
  const plugin = officeServerPluginForUnit(studio.authority, input.unitId)
  if (!plugin) throw new OfficeOleError('OLE_COLLABORATION_REQUIRED', '请先连接附件来源文档的协作服务。')
  const session = plugin.session(input.unitId), type = officeOleOfficeType(input.file.mimeType), userId = studio.currentUserId
  if (!session || type === undefined) throw new OfficeOleError('OLE_CONVERSION_UNAVAILABLE', '附件来源连接或文件类型不可用。')
  const current = () => {
    options.signal.throwIfAborted()
    if (studio.isDisposed || studio.currentUserId !== userId || officeServerPluginForUnit(studio.authority, input.unitId) !== plugin || plugin.session(input.unitId) !== session)
      throw new OfficeOleError('OLE_CONNECTION_CHANGED', '附件来源的协作连接已更换。')
  }
  let cache = creations.get(studio)
  if (!cache) { cache = new Map(); creations.set(studio, cache) }
  const id = JSON.stringify([input.unitId, input.carrierId])
  let creation = cache.get(id)
  if (!creation || creation.attachmentId !== input.attachmentId || creation.owner !== plugin || creation.session !== session || creation.userId !== userId) {
    if (!cache.has(id) && cache.size >= 4) throw new OfficeOleError('OLE_TASK_LIMIT', '同时保留的附件转换任务超过 4 项，请关闭已结束的任务。')
    creation = { unitId: 'ole-online-' + crypto.randomUUID(), attachmentId: input.attachmentId,
      owner: plugin, session, userId }; cache.set(id, creation)
  }
  current()
  if (creation.created) return { unitId: creation.unitId, type }
  if (!creation.model) {
    options.onStage('reading')
    const bytes = await readOfficeOleFile(input.file, io, options.signal)
    current(); options.onStage('converting')
    const result = await parse(new File([bytes], input.file.name, { type: input.file.mimeType }), { unitId: creation.unitId,
      signal: options.signal, isCurrent: () => { try { current(); return true } catch { return false } } })
    current()
    if (result.model.id !== creation.unitId || result.kind !== (type === 1 ? 'document' : 'workbook'))
      throw new OfficeOleError('OLE_CONVERSION_TYPE_MISMATCH', '转换结果的文档身份或类型不一致。')
    const model = await prepareOfficeOleModel(result.model, 'json', io, undefined, options.signal)
    current()
    // File records are assigned to the final Unit before the transaction. No
    // visible placeholder Unit or browser upload to an absent Unit is needed.
    const media: OfficeServerPreparedMedia[] = [], byHash = new Map<string, OfficeServerPreparedMedia>()
    let retainedBytes = 0
    await visitOfficeOleModels(model, async nested => {
      const resource = readOfficeOleResource(nested)
      for (const carrier of officeOleCarriers(nested)) collectOfficeOleNativeFiles(carrier.metadata, resource.files, true)
      for (const file of Object.values(resource.files)) {
        let record = byHash.get(file.sha256)
        if (!record) {
          retainedBytes += Math.ceil(file.size / 3) * 4
          if (retainedBytes > OFFICE_OLE_MAX_BYTES) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '转换附件及嵌套附件超过 50 MiB 编码预算。')
          const retained = await readOfficeOleFile(file, io, options.signal)
          current(); record = { mediaId: crypto.randomUUID(), name: file.name, mimeType: file.mimeType, size: file.size,
            sha256: file.sha256, dataBase64: officeOleBase64(retained) }
          media.push(record); byHash.set(file.sha256, record)
        }
        file.attachment = { unitId: creation!.unitId, mediaId: record.mediaId, size: file.size, sha256: file.sha256 }; delete file.dataBase64
      }
      if (Object.keys(resource.files).length) writeOfficeOleResource(nested, resource)
    }, options.signal)
    model.name = input.fileName; model.modified = false
    retainedBytes += new TextEncoder().encode(JSON.stringify(model)).byteLength
    if (retainedBytes + [...cache.values()].filter(value => value !== creation).reduce((sum, value) => sum + (value.retainedBytes ?? 0), 0) > 64 * 1024 * 1024)
      throw new OfficeOleError('OLE_TASK_MEMORY_LIMIT', '附件转换重试缓存超过 64 MiB。')
    creation.model = model; creation.media = media; creation.retainedBytes = retainedBytes
  }
  current(); options.onStage('creating')
  await plugin.client.createUnitWithMedia(cloneSyncValue(creation.model), creation.media ?? [], { signal: options.signal })
  creation.created = true; creation.model = undefined; creation.media = undefined; creation.retainedBytes = 0
  current()
  return { unitId: creation.unitId, type }
}
