import type { PdfSnapshot } from '../../api/pdf-facade.ts'
import type { OfficeOleAttachmentRef } from '../../domain/office-ole-attachment.ts'
import { officeOleBase64, officeOleDigest } from '../attachments/office-ole-io.ts'
import { isPdfContentImageFormat, MAX_PDF_IMAGE_ASSETS, MAX_PDF_IMAGE_BYTES, type PdfContentImageAsset } from '../pdf/pdf-content-object-model.ts'
import { type OfficeServerClient, type OfficeServerPreparedMedia, type OfficeServerRequestOptions } from './office-server-client.ts'
import { cloneSyncValue, OfficeServerError, syncIdentity, syncInteger, syncRecord, syncString, type SyncRecord, type SyncSnapshot } from './office-server-protocol.ts'

export interface ConfirmedOfficePdf {
  snapshot: PdfSnapshot
  revision: number
  confirmed: SyncSnapshot
}

export interface OfficePdfRevisionOptions extends OfficeServerRequestOptions {
  revision?: number
}

export interface OfficePdfResourceCache {
  read(reference: OfficeOleAttachmentRef, mimeType: string): Promise<Blob | undefined>
  write(reference: OfficeOleAttachmentRef, blob: Blob): Promise<void>
}

const PDF_MIME = 'application/pdf'
const MAX_CREATE_JSON_BYTES = 128 * 1024 * 1024

function imageFormat(value: unknown): PdfContentImageAsset['format'] {
  if (!isPdfContentImageFormat(value)) throw new OfficeServerError('PROTOCOL_INVALID', '服务端 PDF 包含未知图片格式。')
  return value
}

function mediaReference(value: unknown, unitId: string): OfficeOleAttachmentRef {
  syncRecord(value, 'PDF 文件资源')
  const mediaId = syncIdentity(value.mediaId), sha256 = syncString(value.sha256), size = syncInteger(value.size)
  if (value.unitId !== unitId || !size || !/^[a-f\d]{64}$/.test(sha256)) {
    throw new OfficeServerError('PROTOCOL_INVALID', 'PDF 文件资源的所属文档、长度或校验无效。')
  }
  return { unitId, mediaId, sha256, size }
}

function pdfModel(value: SyncSnapshot): SyncRecord {
  const { model, unitId } = value
  if (model.kind !== 'pdf' || model.version !== 1 || model.id !== unitId || !Array.isArray(model.pages)
    || model.pages.length < 1 || model.pages.length > 4000 || !Array.isArray(model.imageAssets) || model.imageAssets.length > MAX_PDF_IMAGE_ASSETS
    || !Object.hasOwn(model, 'source')) throw new OfficeServerError('PROTOCOL_INVALID', '服务端 PDF 快照无效。')
  return model
}

export function officePdfMedia(confirmed: SyncSnapshot): readonly { reference: OfficeOleAttachmentRef; mimeType: string }[] {
  const { unitId } = confirmed, model = pdfModel(confirmed)
  const result = model.source === null ? [] : [{ reference: mediaReference(model.source, unitId), mimeType: PDF_MIME }]
  const assets = model.imageAssets as unknown[]
  for (const asset of assets) {
    syncRecord(asset, 'PDF 图片资源')
    result.push({ reference: mediaReference(asset.reference, unitId), mimeType: `image/${imageFormat(asset.format)}` })
  }
  return result
}

export function officePdfAuthorFields(snapshot: PdfSnapshot) {
  const pages = snapshot.pages.map(page => ({
    ...page,
    links: page.links ?? [],
    removedLinks: (page.removedLinks ?? []).map(id => ({ id })),
    annotations: page.annotations ?? [],
    ...(page.annotationOrder?.length && { annotationOrder: page.annotationOrder.map(id => ({ id })) }),
    removedAnnotations: (page.removedAnnotations ?? []).map(id => ({ id })),
    formValues: (page.formValues ?? []).map(field => ({ id: field.fieldId, ...field })),
  }))
  return { id: snapshot.id, kind: 'pdf', version: 1, name: snapshot.name, pages,
    ...(snapshot.paperSize ? { paperSize: snapshot.paperSize } : {}) }
}

function modelFromSnapshot(snapshot: PdfSnapshot, source: OfficeOleAttachmentRef | null,
  imageAssets: readonly { id: string; format: PdfContentImageAsset['format']; reference: OfficeOleAttachmentRef }[]): SyncRecord {
  const value = cloneSyncValue({ ...officePdfAuthorFields(snapshot), source, imageAssets })
  syncRecord(value)
  return value
}

export function officePdfSnapshotPage(value: unknown): PdfSnapshot['pages'][number] {
  syncRecord(value, '服务端 PDF 页')
  const { annotations, links, removedAnnotations, annotationOrder, removedLinks, formValues, ...page } = value
  const items = (values: unknown): unknown[] => {
    if (values === undefined) return []
    if (!Array.isArray(values)) throw new OfficeServerError('PROTOCOL_INVALID', '服务端 PDF 页的元素集合无效。')
    return values
  }
  const identifiers = (values: unknown): string[] => items(values).map(item => {
    syncRecord(item, '移除的 PDF 元素')
    return syncIdentity(item.id)
  })
  const fields = items(formValues).map(item => {
    syncRecord(item, 'PDF 字段')
    if (syncIdentity(item.id) !== item.fieldId) throw new OfficeServerError('PROTOCOL_INVALID', 'PDF 表单字段身份不一致。')
    return { fieldId: item.fieldId, value: item.value, ...(item.reset === undefined ? {} : { reset: item.reset }) }
  })
  const order = identifiers(annotationOrder)
  const removedLinkIds = identifiers(removedLinks), removedAnnotationIds = identifiers(removedAnnotations)
  return { ...page,
    ...(items(annotations).length ? { annotations } : {}),
    ...(items(links).length ? { links } : {}),
    ...(order.length ? { annotationOrder: order } : {}),
    ...(removedAnnotationIds.length ? { removedAnnotations: removedAnnotationIds } : {}),
    ...(removedLinkIds.length ? { removedLinks: removedLinkIds } : {}),
    ...(fields.length ? { formValues: fields } : {}),
  } as unknown as PdfSnapshot['pages'][number]
}

/** Persists PDF sources through the existing unit and media transaction.
 * File conversion continues through the caller's existing PDF Worker.
 */
export class OfficeServerPdfTransport {
  readonly client: OfficeServerClient
  private readonly resources = new WeakMap<Blob, Map<string, OfficeOleAttachmentRef>>()

  constructor(client: OfficeServerClient) { this.client = client }

  private remember(blob: Blob, mimeType: string, reference: OfficeOleAttachmentRef): void {
    const entries = this.resources.get(blob) ?? new Map()
    entries.set(JSON.stringify([reference.unitId, mimeType]), reference)
    this.resources.set(blob, entries)
  }

  async encodeLocal(snapshot: PdfSnapshot, cache: OfficePdfResourceCache, signal?: AbortSignal): Promise<SyncRecord> {
    const unitId = syncIdentity(snapshot.id)
    const bind = async (input: Blob, mimeType: string): Promise<OfficeOleAttachmentRef> => {
      signal?.throwIfAborted()
      const key = JSON.stringify([unitId, mimeType]), existing = this.resources.get(input)?.get(key)
      const blob = input.type === mimeType ? input : input.slice(0, input.size, mimeType)
      if (existing) { await cache.write(existing, blob); return existing }
      const unitHash = await officeOleDigest(new TextEncoder().encode(unitId))
      const sha256 = await officeOleDigest(new Uint8Array(await blob.arrayBuffer()))
      signal?.throwIfAborted()
      const reference = { unitId, mediaId: `pdf-${unitHash}-${mimeType.split('/')[1]}-${sha256}`, sha256, size: blob.size }
      await cache.write(reference, blob)
      this.remember(input, mimeType, reference)
      return reference
    }
    const source = snapshot.source && await bind(snapshot.source, PDF_MIME)
    const imageAssets: Array<{ id: string; format: PdfContentImageAsset['format']; reference: OfficeOleAttachmentRef }> = []
    for (const { id, format, blob } of snapshot.imageAssets ?? []) imageAssets.push({ id, format, reference: await bind(blob, `image/${imageFormat(format)}`) })
    return modelFromSnapshot(snapshot, source, imageAssets)
  }

  async create(snapshot: PdfSnapshot, options: OfficeServerRequestOptions = {}): Promise<ConfirmedOfficePdf> {
    const { signal } = options, unitId = syncIdentity(snapshot.id)
    const virtualAssets = snapshot.imageAssets ?? []
    const total = (snapshot.source?.size ?? 0) + virtualAssets.reduce((sum, asset) => sum + asset.blob.size, 0)
    if (Math.ceil(total / 3) * 4 > MAX_CREATE_JSON_BYTES) {
      throw new OfficeServerError('RESOURCE_LIMIT', 'PDF 初始化资源超出持久创建请求预算。')
    }
    signal?.throwIfAborted()
    const unitHash = await officeOleDigest(new TextEncoder().encode(unitId))
    const media = new Map<string, OfficeServerPreparedMedia>()
    // Reuse the atomic creation protocol. Later confirmed revisions carry only media references.
    const prepare = async (file: Blob, mimeType: string, name: string): Promise<OfficeOleAttachmentRef> => {
      signal?.throwIfAborted()
      const bytes = new Uint8Array(await file.arrayBuffer()), sha256 = await officeOleDigest(bytes)
      signal?.throwIfAborted()
      const mediaId = `pdf-${unitHash}-${mimeType.split('/')[1]}-${sha256}`
      if (!media.has(mediaId)) media.set(mediaId, { mediaId, name, mimeType, size: bytes.byteLength, sha256, dataBase64: officeOleBase64(bytes) })
      const reference = { unitId, mediaId, size: bytes.byteLength, sha256 }
      this.remember(file, mimeType, reference)
      return reference
    }
    const source = snapshot.source && await prepare(snapshot.source, PDF_MIME, 'source.pdf')
    const imageAssets: Array<{ id: string; format: PdfContentImageAsset['format']; reference: OfficeOleAttachmentRef }> = []
    for (const { id, format, blob } of virtualAssets) imageAssets.push({ id, format,
      reference: await prepare(blob, `image/${imageFormat(format)}`, `${syncIdentity(id)}.${format}`) })
    const model = modelFromSnapshot(snapshot, source, imageAssets)
    const confirmed = await this.client.createUnitWithMedia(model, [...media.values()], options)
    pdfModel(confirmed)
    if (confirmed.unitId !== unitId || confirmed.revision !== 0) throw new OfficeServerError('PROTOCOL_INVALID', '确认的 PDF 初始修订无效。')
    return { snapshot, revision: confirmed.revision, confirmed }
  }

  async hydrate(confirmed: SyncSnapshot, options: OfficeServerRequestOptions = {}, cache?: OfficePdfResourceCache, localOnly = false): Promise<PdfSnapshot> {
    const model = pdfModel(confirmed), id = confirmed.unitId, { signal } = options
    const assets = model.imageAssets as unknown[]
    const loaded = new Map<string, { reference: OfficeOleAttachmentRef; mimeType: string; blob: Blob }>()
    const imageAssets: PdfContentImageAsset[] = []
    let imageBytes = 0
    const read = async (reference: OfficeOleAttachmentRef, mimeType: string): Promise<Blob> => {
      signal?.throwIfAborted()
      const known = loaded.get(reference.mediaId)
      if (known) {
        if (known.reference.sha256 !== reference.sha256 || known.reference.size !== reference.size || known.mimeType !== mimeType) {
          throw new OfficeServerError('PROTOCOL_INVALID', '同一 PDF 资源有冲突的身份或格式。')
        }
        return known.blob
      }
      const retained = await cache?.read(reference, mimeType)
      if (!retained && localOnly) throw new OfficeServerError('OFFLINE_RESOURCE_MISSING', '确认 PDF 的离线文件资源缺失。')
      const bytes = retained ? new Uint8Array(await retained.arrayBuffer()) : await this.client.readMedia(reference, options)
      if (bytes.byteLength !== reference.size || await officeOleDigest(bytes) !== reference.sha256) {
        throw new OfficeServerError('PROTOCOL_INVALID', 'PDF 资源的长度或 SHA-256 与确认版本不一致。')
      }
      signal?.throwIfAborted()
      const blob = retained ?? new Blob([bytes], { type: mimeType })
      if (!retained) await cache?.write(reference, blob)
      this.remember(blob, mimeType, reference)
      loaded.set(reference.mediaId, { reference, mimeType, blob })
      return blob
    }
    for (const item of assets) {
      syncRecord(item, 'PDF 图片资源')
      const format = imageFormat(item.format), reference = mediaReference(item.reference, id)
      imageBytes += reference.size
      if (imageBytes > MAX_PDF_IMAGE_BYTES) throw new OfficeServerError('RESOURCE_LIMIT', 'PDF 图片资源超出文档预算。')
      imageAssets.push({ id: syncIdentity(item.id), format, blob: await read(reference, `image/${format}`) })
    }
    const source = model.source === null ? null : await read(mediaReference(model.source, id), PDF_MIME)
    const paperSize = model.paperSize as unknown as PdfSnapshot['paperSize']
    return { version: 1, id, name: syncString(model.name, 'PDF 名称'), source, pages: (model.pages as unknown[]).map(officePdfSnapshotPage),
      ...(paperSize === undefined ? {} : { paperSize }), ...(imageAssets.length ? { imageAssets } : {}) }
  }

  async load(unitId: string, options: OfficePdfRevisionOptions = {}): Promise<ConfirmedOfficePdf> {
    const confirmed = await this.client.snapshot(unitId, options.revision, options)
    if (confirmed.unitId !== unitId || options.revision !== undefined && confirmed.revision !== options.revision) {
      throw new OfficeServerError('PROTOCOL_INVALID', '读取的 PDF 或修订与请求不一致。')
    }
    return { snapshot: await this.hydrate(confirmed, options), revision: confirmed.revision, confirmed }
  }

  async exportConfirmed(unitId: string, toFile: (snapshot: PdfSnapshot, signal?: AbortSignal) => Promise<File>,
    options: OfficePdfRevisionOptions = {}): Promise<File> {
    const confirmed = await this.client.pdfExportSnapshot(unitId, options.revision, options)
    const snapshot = await this.hydrate(confirmed, options)
    const file = await toFile(snapshot, options.signal)
    options.signal?.throwIfAborted()
    const policy = await this.client.permissions(unitId, options)
    if (policy.unitId !== unitId || !policy.capabilities.view || !policy.capabilities.export
      || (policy.validUntil ?? Infinity) <= Date.now()) {
      throw new OfficeServerError('PERMISSION_DENIED', '当前权限不允许导出已确认的 PDF。', 403)
    }
    options.signal?.throwIfAborted()
    return file
  }

  history(unitId: string, beforeRevision?: number, options?: OfficeServerRequestOptions) {
    return this.client.history(unitId, beforeRevision, options)
  }

  async restore(unitId: string, input: Parameters<OfficeServerClient['restore']>[1], options?: OfficeServerRequestOptions) {
    const change = await this.client.restore(unitId, input, options)
    if (change.unitId !== unitId || change.transactionId !== input.requestId || change.clientId !== input.clientId
      || change.baseServerRevision !== input.baseServerRevision || change.serverRevision !== input.baseServerRevision + 1) {
      throw new OfficeServerError('PROTOCOL_INVALID', 'PDF 历史恢复确认与请求不一致。')
    }
    return change
  }
}
