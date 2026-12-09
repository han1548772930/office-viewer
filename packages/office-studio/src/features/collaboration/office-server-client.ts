import { OFFICE_SERVER_PROTOCOL, OfficeServerError, cloneSyncValue, decodeOfficeServerJob, decodeOfficeServerPolicy, decodeOfficeServerComment, decodeSyncChangeset, decodeSyncPage, decodeSyncSnapshot,
  syncIdentity, syncInteger, syncProtocol, syncRecord, syncString, type OfficeJobKind, type OfficeServerJob, type SyncChangeset, type SyncChangesetPage,
  type SyncRequest, type SyncSnapshot, type SyncValue, type SyncVersionPage, type OfficeServerPolicy, type OfficeServerGrant, type OfficeServerComment,
  type OfficeServerCommentWrite } from './office-server-protocol'
import { decodeOfficePresenceMember, type OfficePresencePage, type OfficePresenceValue } from './office-presence-value'
import { decodeOfficeServerEmbedding, type OfficeServerEmbedding, type OfficeServerResolvedEmbedding } from './office-server-embedding'
import type { OfficeOleAttachmentRef } from '../../domain/office-ole-attachment'
import { officeOleDigest } from '../attachments/office-ole-io'
import { decodeSyncLinkedChangeset, decodeSyncLinkedRequest, type SyncLinkedChangeset, type SyncLinkedRequest } from './sync-linked-protocol.ts'
import { assertOfficeChatWrite, decodeOfficeChatPage, type OfficeChatPage, type OfficeChatWrite } from './office-chat-protocol.ts'
import { assertExternalCreate, assertExternalUpdate, decodeExternalAccess, decodeDirectoryPage, decodeServerIdentity, externalDisplayName,
  type OfficeExternalAccess, type OfficeExternalAccessCreate, type OfficeExternalAccessUpdate, type OfficeServerIdentity,
  type OfficeDirectoryQuery, type OfficeDirectoryPage } from './office-external-access'

export interface OfficeServerClientOptions {
  baseUrl: string
  token: () => string | Promise<string>
  fetch?: typeof globalThis.fetch
  timeoutMs?: number
  maxResponseBytes?: number
}
export interface OfficeServerRequestOptions { signal?: AbortSignal }
export interface OfficeServerPreparedMedia {
  mediaId: string; name: string; mimeType: string; size: number; sha256: string; dataBase64: string
}
async function abortableToken(provider: () => string | Promise<string>, signal: AbortSignal): Promise<string> {
  let abort: (() => void) | undefined
  try {
    return await Promise.race([Promise.resolve().then(provider), new Promise<never>((_, reject) => {
      abort = () => reject(new DOMException('后端登录请求已取消。', 'AbortError'))
      signal.addEventListener('abort', abort, { once: true }); if (signal.aborted) abort()
    })])
  } finally { if (abort) signal.removeEventListener('abort', abort) }
}
export class OfficeServerClient {
  async chat(unitId: string, afterSequence?: number, options: OfficeServerRequestOptions = {}): Promise<OfficeChatPage> {
    if (afterSequence !== undefined) syncInteger(afterSequence)
    const query = afterSequence === undefined ? '' : `&afterSequence=${afterSequence}`
    return decodeOfficeChatPage(await this.request(this.unit(unitId) + '/chat?limit=100' + query, 'GET', undefined, options), unitId)
  }
  async sendChat(unitId: string, input: OfficeChatWrite, options: OfficeServerRequestOptions = {}): Promise<OfficeChatPage> {
    assertOfficeChatWrite(input)
    const page = decodeOfficeChatPage(await this.request(this.unit(unitId) + '/chat', 'POST', { protocolVersion: OFFICE_SERVER_PROTOCOL, ...input }, options), unitId)
    if (!page.messages.length || page.hasMore || page.messages.some(message => message.requestId !== input.requestId)
      || page.messages.map(message => message.text).join('') !== input.text) throw new OfficeServerError('PROTOCOL_INVALID', '聊天确认与发送内容不一致。')
    return page
  }
  readonly baseUrl: string
  private readonly fetcher: typeof globalThis.fetch
  private readonly active = new Set<AbortController>()
  private disposed = false
  private loginToken?: string
  private readonly options: OfficeServerClientOptions;
  constructor(options: OfficeServerClientOptions) {
    this.options = options;
    
    const url = new URL(options.baseUrl)
    if (!['http:', 'https:'].includes(url.protocol) || url.username || url.password || url.search || url.hash) throw new TypeError('后端地址必须是无凭据的 HTTP(S) URL。')
    url.pathname = url.pathname.replace(/\/$/, '').replace(/\/api\/v1$/, '') + '/api/v1/'
    this.baseUrl = url.href
    this.fetcher = options.fetch ?? globalThis.fetch.bind(globalThis)
    for (const value of [options.timeoutMs ?? 30_000, options.maxResponseBytes ?? 128 * 1024 * 1024]) if (!Number.isSafeInteger(value) || value <= 0) throw new RangeError('后端请求预算必须为正整数。')
  }
  private async request(path: string, method: string, body: SyncValue | undefined, options: OfficeServerRequestOptions = {}, binary = false,
    upload?: { body: File; mimeType: string; name: string }): Promise<unknown> {
    if (this.disposed) throw new OfficeServerError('DISPOSED', '后端连接已释放。')
    const controller = new AbortController(), abort = () => controller.abort(options.signal?.reason)
    this.active.add(controller); options.signal?.addEventListener('abort', abort, { once: true })
    if (options.signal?.aborted) abort()
    let timedOut = false
    const timer = setTimeout(() => { timedOut = true; controller.abort() }, this.options.timeoutMs ?? 30_000)
    try {
      const token = await abortableToken(this.options.token, controller.signal)
      if (!token || /[\r\n]/.test(token)) throw new OfficeServerError('AUTH_REQUIRED', '后端连接缺少有效登录凭据。', 401)
      if (this.loginToken !== undefined && token !== this.loginToken) throw new OfficeServerError('AUTH_CHANGED', '后端凭据已更换，请释放旧连接并重新登录。', 401)
      this.loginToken = token
      if (controller.signal.aborted) throw new DOMException('后端请求已取消。', 'AbortError')
      const headers: Record<string, string> = { Authorization: `Bearer ${token}`, Accept: binary ? '*/*' : 'application/json' }
      if (body !== undefined) headers['Content-Type'] = 'application/json'
      if (upload) { headers['Content-Type'] = upload.mimeType; headers['X-Media-Name'] = encodeURIComponent(upload.name) }
      const response = await this.fetcher(new URL(path, this.baseUrl), { method, headers,
        ...(upload ? { body: upload.body } : body === undefined ? {} : { body: JSON.stringify(body) }),
        signal: controller.signal, credentials: 'omit', cache: 'no-store', redirect: 'error' })
      const max = this.options.maxResponseBytes ?? 128 * 1024 * 1024, length = Number(response.headers.get('content-length'))
      if (length > max) { controller.abort(); throw new OfficeServerError('RESOURCE_LIMIT', '后端响应超过字节预算。') }
      const chunks: Uint8Array[] = []; let bytes = 0
      if (response.body) {
        const reader = response.body.getReader()
        try {
          for (;;) {
            const chunk = await reader.read()
            if (chunk.done) break
            bytes += chunk.value.byteLength
            if (bytes > max) { await reader.cancel(); throw new OfficeServerError('RESOURCE_LIMIT', '后端响应超过字节预算。') }
            chunks.push(chunk.value)
          }
        } finally { reader.releaseLock() }
      }
      const buffer = new Uint8Array(bytes); let offset = 0
      for (const chunk of chunks) { buffer.set(chunk, offset); offset += chunk.length }
      if (binary && response.ok) return buffer
      let text: string
      try { text = new TextDecoder('utf-8', { fatal: true }).decode(buffer) }
      catch { throw new OfficeServerError('PROTOCOL_INVALID', '后端响应不是有效 UTF-8。', response.status) }
      let data: unknown
      try { data = text ? JSON.parse(text) : null } catch { throw new OfficeServerError('PROTOCOL_INVALID', '后端响应不是有效 JSON。', response.status) }
      if (!response.ok) {
        let failure: OfficeServerError
        try {
          syncRecord(data, '后端错误')
          const error = data.error && typeof data.error === 'object' && !Array.isArray(data.error) ? data.error : data
          failure = new OfficeServerError(syncString(error.code), syncString(error.message, '错误信息'), response.status, error.retryable === true,
            error.details === undefined ? undefined : cloneSyncValue(error.details))
        } catch {
          failure = new OfficeServerError('PROTOCOL_INVALID', '后端错误响应的结构无效。', response.status)
        }
        throw failure
      }
      return data
    } catch (error) {
      if (timedOut) throw new OfficeServerError('REQUEST_TIMEOUT', '后端请求超时，未确认的事务将保留以供重试。', 0, true)
      if (error instanceof OfficeServerError || controller.signal.aborted) throw error
      throw new OfficeServerError('NETWORK_ERROR', error instanceof Error ? error.message : '后端连接失败。', 0, true)
    } finally { clearTimeout(timer); options.signal?.removeEventListener('abort', abort); this.active.delete(controller) }
  }
  private unit(unitId: string): string { return `units/${encodeURIComponent(syncIdentity(unitId))}` }
  async identity(options?: OfficeServerRequestOptions): Promise<OfficeServerIdentity> {
    return decodeServerIdentity(await this.request('me', 'GET', undefined, options))
  }
  /** Bind a previously authorized offline PDF to the same bearer credential. */
  async pdfOfflineCredentialFingerprint(options: OfficeServerRequestOptions = {}): Promise<string> {
    if (this.disposed) throw new OfficeServerError('DISPOSED', '后端连接已释放。')
    const signal = options.signal ?? new AbortController().signal
    const token = await abortableToken(this.options.token, signal)
    signal.throwIfAborted()
    if (!token || /[\r\n]/.test(token)) throw new OfficeServerError('AUTH_REQUIRED', '后端连接缺少有效登录凭据。', 401)
    if (this.loginToken !== undefined && this.loginToken !== token) throw new OfficeServerError('AUTH_CHANGED', '后端凭据已更换。', 401)
    const bytes = new TextEncoder().encode(JSON.stringify(['office-pdf-offline', this.baseUrl, token]))
    try { return await officeOleDigest(bytes) }
    finally { bytes.fill(0) }
  }
  async acceptExternalAccess(displayName: string, options?: OfficeServerRequestOptions): Promise<OfficeExternalAccess> {
    const value = await this.request('access/accept', 'POST', { protocolVersion: OFFICE_SERVER_PROTOCOL, displayName: externalDisplayName(displayName) }, options)
    syncRecord(value); syncProtocol(value); const access = decodeExternalAccess(value.access); syncRecord(value.identity)
    if (value.identity.userId !== access.userId || value.identity.displayName !== access.displayName || access.acceptedAt === null || access.revoked)
      throw new OfficeServerError('PROTOCOL_INVALID', '接受外部访问的身份不匹配。')
    return access
  }
  async renameExternalIdentity(displayName: string, options?: OfficeServerRequestOptions): Promise<OfficeServerIdentity> {
    return decodeServerIdentity(await this.request('me/display-name', 'PUT', { protocolVersion: OFFICE_SERVER_PROTOCOL, displayName: externalDisplayName(displayName) }, options))
  }
  async externalAccess(unitId: string, after?: string, options?: OfficeServerRequestOptions): Promise<{ access: OfficeExternalAccess[]; hasMore: boolean }> {
    const value = await this.request(`${this.unit(unitId)}/external-access?limit=100${after ? `&after=${encodeURIComponent(syncIdentity(after))}` : ''}`, 'GET', undefined, options)
    syncRecord(value); syncProtocol(value)
    if (value.unitId !== unitId || !Array.isArray(value.access) || value.access.length > 100 || typeof value.hasMore !== 'boolean' || value.hasMore && value.access.length !== 100)
      throw new OfficeServerError('PROTOCOL_INVALID', '外部访问分页无效。')
    const access = value.access.map(item => decodeExternalAccess(item, unitId))
    if (new Set(access.map(item => item.accessId)).size !== access.length || access.some(item => after && item.accessId <= after))
      throw new OfficeServerError('PROTOCOL_INVALID', '外部访问分页顺序无效。')
    return { access, hasMore: value.hasMore }
  }
  async createExternalAccess(unitId: string, input: OfficeExternalAccessCreate, options?: OfficeServerRequestOptions): Promise<OfficeExternalAccess> {
    assertExternalCreate(input)
    const value = await this.request(`${this.unit(unitId)}/external-access`, 'POST', cloneSyncValue({ protocolVersion: OFFICE_SERVER_PROTOCOL, ...input }), options)
    syncRecord(value); syncProtocol(value); return decodeExternalAccess(value.access, unitId)
  }
  async updateExternalAccess(unitId: string, accessId: string, input: OfficeExternalAccessUpdate, options?: OfficeServerRequestOptions): Promise<OfficeExternalAccess> {
    assertExternalUpdate(input)
    const value = await this.request(`${this.unit(unitId)}/external-access/${encodeURIComponent(syncIdentity(accessId))}`, 'PUT', cloneSyncValue({ protocolVersion: OFFICE_SERVER_PROTOCOL, ...input }), options)
    syncRecord(value); syncProtocol(value); const access = decodeExternalAccess(value.access, unitId)
    if (access.accessId !== accessId) throw new OfficeServerError('PROTOCOL_INVALID', '外部访问确认身份不匹配。')
    return access
  }
  async members(unitId: string, input: OfficeDirectoryQuery, options?: OfficeServerRequestOptions): Promise<OfficeDirectoryPage> {
    if (!['info', 'mention'].includes(input.kind) || (input.ids?.length ?? 0) > 100 || (input.search?.length ?? 0) > 128
      || input.ids?.length && (input.after || input.search)) throw new TypeError('成员查询参数无效。')
    input.ids?.forEach(id => syncIdentity(id)); if (input.after) syncIdentity(input.after)
    const query = { ...input, ids: input.ids ? [...input.ids] : undefined }
    const body = { protocolVersion: OFFICE_SERVER_PROTOCOL, kind: query.kind, ids: query.ids ?? [], after: query.after ?? '', search: query.search ?? '' }
    return decodeDirectoryPage(await this.request(`${this.unit(unitId)}/members`, 'POST', body, options), unitId, query)
  }
  async submitLinked(request: SyncLinkedRequest, options?: OfficeServerRequestOptions): Promise<SyncLinkedChangeset> {
    const captured = decodeSyncLinkedRequest(cloneSyncValue(request))
    return decodeSyncLinkedChangeset(await this.request('linked-changesets', 'POST', cloneSyncValue(captured), options), captured)
  }
  async createUnit(model: SyncValue, options?: OfficeServerRequestOptions): Promise<SyncSnapshot> {
    syncRecord(model, '文档模型')
    return decodeSyncSnapshot(await this.request('units', 'POST', { protocolVersion: 1, unitId: syncIdentity(model.id), model }, options))
  }
  /** Final Unit, media and initial snapshot become visible in one transaction. */
  async createUnitWithMedia(model: SyncValue, media: readonly OfficeServerPreparedMedia[], options?: OfficeServerRequestOptions): Promise<SyncSnapshot> {
    syncRecord(model, '文档模型')
    const unitId = syncIdentity(model.id)
    const result = decodeSyncSnapshot(await this.request('units/with-media', 'POST',
      cloneSyncValue({ protocolVersion: 1, unitId, model, media }), options))
    if (result.unitId !== unitId) throw new OfficeServerError('PROTOCOL_INVALID', '创建结果的文档身份不一致。')
    return result
  }
  async uploadMedia(file: File, targetUnitId: string, options?: OfficeServerRequestOptions): Promise<OfficeOleAttachmentRef> {
    const bytes = new Uint8Array(await file.arrayBuffer()), sha256 = await officeOleDigest(bytes)
    options?.signal?.throwIfAborted()
    const result = await this.request(this.unit(targetUnitId) + '/media', 'POST', undefined, options, false,
      { body: file, mimeType: file.type || 'application/octet-stream', name: file.name })
    syncRecord(result, '附件上传结果')
    if (result.unitId !== targetUnitId || result.byteLength !== bytes.length || result.sha256 !== sha256)
      throw new OfficeServerError('PROTOCOL_INVALID', '附件上传的目标、长度或 SHA-256 不一致。')
    return { unitId: targetUnitId, mediaId: syncIdentity(result.mediaId), size: bytes.length, sha256 }
  }
  async stagePdfMedia(file: File, target: OfficeOleAttachmentRef, options?: OfficeServerRequestOptions): Promise<void> {
    if (file.size !== target.size) throw new OfficeServerError('PROTOCOL_INVALID', '待上传的 PDF 资源长度不一致。')
    const path = `${this.unit(target.unitId)}/media/${encodeURIComponent(syncIdentity(target.mediaId))}`
    const value = await this.request(path, 'PUT', undefined, options, false, { body: file, mimeType: file.type, name: file.name })
    syncRecord(value, 'PDF 资源暂存结果')
    if (value.unitId !== target.unitId || value.mediaId !== target.mediaId || value.sha256 !== target.sha256 || value.byteLength !== target.size) {
      throw new OfficeServerError('PROTOCOL_INVALID', '服务端的 PDF 资源暂存确认与请求不一致。')
    }
  }
  async readMedia(reference: OfficeOleAttachmentRef, options?: OfficeServerRequestOptions): Promise<Uint8Array<ArrayBuffer>> {
    const result = await this.request(`${this.unit(reference.unitId)}/media/${encodeURIComponent(syncIdentity(reference.mediaId))}`, 'GET', undefined, options, true)
    if (!(result instanceof Uint8Array) || !(result.buffer instanceof ArrayBuffer) || result.byteLength !== reference.size) {
      throw new OfficeServerError('PROTOCOL_INVALID', '附件原文件长度无效。')
    }
    return new Uint8Array(result.buffer, result.byteOffset, result.byteLength)
  }
  async snapshot(unitId: string, revision?: number, options?: OfficeServerRequestOptions): Promise<SyncSnapshot> {
    return decodeSyncSnapshot(await this.request(this.unit(unitId) + '/snapshot' + (revision === undefined ? '' : `?revision=${syncInteger(revision)}`), 'GET', undefined, options))
  }
  async pdfExportSnapshot(unitId: string, revision?: number, options?: OfficeServerRequestOptions): Promise<SyncSnapshot> {
    const query = revision === undefined ? '' : `&revision=${syncInteger(revision)}`
    const confirmed = decodeSyncSnapshot(await this.request(`${this.unit(unitId)}/snapshot?purpose=pdf-export${query}`, 'GET', undefined, options))
    if (confirmed.unitId !== unitId || confirmed.model.kind !== 'pdf' || revision !== undefined && confirmed.revision !== revision) {
      throw new OfficeServerError('PROTOCOL_INVALID', '确认导出的 PDF 或修订不一致。')
    }
    return confirmed
  }
  async changesets(unitId: string, afterRevision: number, options?: OfficeServerRequestOptions): Promise<SyncChangesetPage> {
    return decodeSyncPage(await this.request(`${this.unit(unitId)}/changesets?afterRevision=${syncInteger(afterRevision)}&limit=100`, 'GET', undefined, options))
  }
  async submit(unitId: string, request: SyncRequest, options?: OfficeServerRequestOptions): Promise<SyncChangeset> {
    return decodeSyncChangeset(await this.request(this.unit(unitId) + '/changesets', 'POST', cloneSyncValue(request), options))
  }
  async history(unitId: string, beforeRevision?: number, options?: OfficeServerRequestOptions): Promise<SyncVersionPage> {
    const value = await this.request(this.unit(unitId) + '/history?limit=100' + (beforeRevision === undefined ? '' : `&beforeRevision=${syncInteger(beforeRevision)}`), 'GET', undefined, options)
    syncRecord(value); syncProtocol(value)
    if (!Array.isArray(value.versions) || value.versions.length > 1000 || typeof value.hasMore !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '版本分页无效。')
    const revision = syncInteger(value.revision), returnedUnitId = syncIdentity(value.unitId)
    const versions = value.versions.map(item => { syncRecord(item); return { revision: syncInteger(item.revision), timestamp: syncInteger(item.timestamp),
      ...(item.userId == null ? {} : { userId: syncString(item.userId) }), ...(item.label == null ? {} : { label: syncString(item.label, '标签') }) } })
    if (returnedUnitId !== unitId || value.hasMore && !versions.length || versions.some((item, index) => item.revision > revision
      || beforeRevision !== undefined && item.revision >= beforeRevision || index > 0 && item.revision >= versions[index - 1]!.revision)) {
      throw new OfficeServerError('PROTOCOL_INVALID', '版本分页的文档、顺序或游标无效。')
    }
    return { protocolVersion: 1, unitId: returnedUnitId, revision, hasMore: value.hasMore, versions }
  }
  async restore(unitId: string, input: { requestId: string; clientId: string; baseServerRevision: number; sourceRevision: number }, options?: OfficeServerRequestOptions): Promise<SyncChangeset> {
    return decodeSyncChangeset(await this.request(this.unit(unitId) + '/restore', 'POST', cloneSyncValue({ protocolVersion: OFFICE_SERVER_PROTOCOL, ...input }), options))
  }
  async createJob(unitId: string, sourceRevision: number, kind: OfficeJobKind, requestId: string = crypto.randomUUID(), options?: OfficeServerRequestOptions): Promise<OfficeServerJob> {
    return decodeOfficeServerJob(await this.request(this.unit(unitId) + '/jobs', 'POST', cloneSyncValue({ protocolVersion: 1, requestId, sourceRevision, kind }), options))
  }
  async job(unitId: string, jobId: string, options?: OfficeServerRequestOptions): Promise<OfficeServerJob> {
    return decodeOfficeServerJob(await this.request(`${this.unit(unitId)}/jobs/${encodeURIComponent(syncString(jobId))}`, 'GET', undefined, options))
  }
  async cancelJob(unitId: string, jobId: string, options?: OfficeServerRequestOptions): Promise<OfficeServerJob> {
    return decodeOfficeServerJob(await this.request(`${this.unit(unitId)}/jobs/${encodeURIComponent(syncString(jobId))}/cancel`, 'POST', undefined, options))
  }
  async jobResult(unitId: string, jobId: string, options?: OfficeServerRequestOptions): Promise<SyncValue> {
    return cloneSyncValue(await this.request(`${this.unit(unitId)}/jobs/${encodeURIComponent(syncString(jobId))}/result`, 'GET', undefined, options))
  }
  async downloadJobResult(unitId: string, jobId: string, options?: OfficeServerRequestOptions): Promise<SyncValue> {
    return cloneSyncValue(await this.request(`${this.unit(unitId)}/jobs/${encodeURIComponent(syncString(jobId))}/result?download=true`, 'GET', undefined, options))
  }
  async permissions(unitId: string, options?: OfficeServerRequestOptions): Promise<OfficeServerPolicy> {
    return decodeOfficeServerPolicy(await this.request(`${this.unit(unitId)}/permissions`, 'GET', undefined, options))
  }
  async setPermissions(unitId: string, expectedGeneration: number, grants: OfficeServerGrant[], options?: OfficeServerRequestOptions): Promise<OfficeServerPolicy> {
    const value = await this.request(`${this.unit(unitId)}/permissions`, 'PUT',
      cloneSyncValue({ protocolVersion: 1, expectedGeneration: syncInteger(expectedGeneration), grants }), options)
    syncRecord(value); syncProtocol(value)
    if (value.unitId !== unitId || value.generation !== expectedGeneration + 1) {
      throw new OfficeServerError('PROTOCOL_INVALID', '服务端确认的权限文档或版本无效。')
    }
    return value.capabilities === undefined ? this.permissions(unitId, options) : decodeOfficeServerPolicy(value)
  }
  async jobs(unitId: string, options?: OfficeServerRequestOptions): Promise<OfficeServerJob[]> {
    const value = await this.request(`${this.unit(unitId)}/jobs?limit=100`, 'GET', undefined, options); syncRecord(value); syncProtocol(value)
    if (!Array.isArray(value.jobs) || value.jobs.length > 1000) throw new OfficeServerError('PROTOCOL_INVALID', '作业列表无效。')
    return value.jobs.map(decodeOfficeServerJob)
  }
  async comments(unitId: string, options?: OfficeServerRequestOptions): Promise<OfficeServerComment[]> {
    const value = await this.request(`${this.unit(unitId)}/comments`, 'GET', undefined, options); syncRecord(value); syncProtocol(value)
    if (!Array.isArray(value.comments) || value.comments.length > 100_000) throw new OfficeServerError('PROTOCOL_INVALID', '评论列表无效。')
    return value.comments.map(decodeOfficeServerComment)
  }
  async writeComment(unitId: string, input: OfficeServerCommentWrite, options?: OfficeServerRequestOptions): Promise<OfficeServerComment> {
    return decodeOfficeServerComment(await this.request(`${this.unit(unitId)}/comments`, 'POST', cloneSyncValue(input), options))
  }
  async embeddingCatalog(unitId: string, options?: OfficeServerRequestOptions): Promise<OfficeServerEmbedding[]> {
    const value = await this.request(this.unit(unitId) + '/embedding-catalog', 'GET', undefined, options)
    syncRecord(value); syncProtocol(value)
    if (!Array.isArray(value.embeddings) || value.embeddings.length > 10_000) throw new OfficeServerError('PROTOCOL_INVALID', '嵌入目录无效。')
    const records = value.embeddings.map(item => decodeOfficeServerEmbedding(item))
    if (new Set(records.map(item => item.embeddingId)).size !== records.length) throw new OfficeServerError('PROTOCOL_INVALID', '嵌入目录包含重复标识。')
    return records
  }
  async embedding(unitId: string, embeddingId: string, options?: OfficeServerRequestOptions): Promise<OfficeServerResolvedEmbedding> {
    const value = await this.request(this.embeddingPath(unitId, embeddingId), 'GET', undefined, options)
    const record = decodeOfficeServerEmbedding(value, true)
    if (record.embeddingId !== embeddingId || record.childId === unitId) throw new OfficeServerError('PROTOCOL_INVALID', '嵌入对象身份无效。')
    return record
  }
  async setEmbedding(unitId: string, input: OfficeServerEmbedding, options?: OfficeServerRequestOptions): Promise<OfficeServerEmbedding> {
    const value = await this.request(this.embeddingPath(unitId, input.embeddingId), 'PUT', cloneSyncValue(input), options)
    const record = decodeOfficeServerEmbedding(value)
    if (record.embeddingId !== input.embeddingId || record.childId !== input.childId || record.mode !== input.mode) {
      throw new OfficeServerError('PROTOCOL_INVALID', '嵌入结果与请求不一致。')
    }
    return record
  }
  async embeddingTargets(unitId: string, embeddingId: string, options?: OfficeServerRequestOptions): Promise<{
    embedding: OfficeServerEmbedding; worksheets: Array<{ value: string; label: string }>
  }> {
    const value = await this.request(this.embeddingPath(unitId, embeddingId) + '/display-targets', 'GET', undefined, options)
    syncRecord(value); syncProtocol(value)
    const embedding = decodeOfficeServerEmbedding(value.embedding)
    if (value.unitId !== unitId || embedding.embeddingId !== embeddingId || embedding.childId === unitId || !Array.isArray(value.worksheets)) {
      throw new OfficeServerError('PROTOCOL_INVALID', '嵌入工作表目录无效。')
    }
    const worksheets = value.worksheets.map(sheet => {
      syncRecord(sheet)
      return { value: syncIdentity(sheet.subUnitId, '嵌入工作表'), label: syncString(sheet.name, '工作表名称') }
    })
    if (new Set(worksheets.map(sheet => sheet.value)).size !== worksheets.length) {
      throw new OfficeServerError('PROTOCOL_INVALID', '嵌入工作表目录包含重复标识。')
    }
    return { embedding, worksheets }
  }
  async removeEmbedding(unitId: string, embeddingId: string, options?: OfficeServerRequestOptions): Promise<void> {
    await this.request(this.embeddingPath(unitId, embeddingId), 'DELETE', undefined, options)
  }
  private embeddingPath(unitId: string, embeddingId: string): string {
    return this.unit(unitId) + '/embeddings/' + encodeURIComponent(syncIdentity(embeddingId))
  }
  async presence(unitId: string, options?: OfficeServerRequestOptions): Promise<OfficePresencePage> {
    const value = await this.request(this.unit(unitId) + '/presence', 'GET', undefined, options)
    syncRecord(value); syncProtocol(value)
    if (!Array.isArray(value.presence) || value.presence.length > 10_000) throw new OfficeServerError('PROTOCOL_INVALID', '协作成员列表无效。')
    return {
      serverTime: value.serverTime === undefined ? Date.now() : syncInteger(value.serverTime, '服务时间'),
      members: value.presence.map(member => decodeOfficePresenceMember(member, unitId)),
    }
  }
  async setPresence(unitId: string, clientId: string, value: SyncValue | OfficePresenceValue, options?: OfficeServerRequestOptions): Promise<void> {
    await this.request(`${this.unit(unitId)}/presence/${encodeURIComponent(syncString(clientId))}`, 'PUT', cloneSyncValue(value, 16 * 1024), options)
  }
  async removePresence(unitId: string, clientId: string, options?: OfficeServerRequestOptions): Promise<void> {
    await this.request(`${this.unit(unitId)}/presence/${encodeURIComponent(syncString(clientId))}`, 'DELETE', undefined, options)
  }
  async events(unitId: string, cursor: number, sessionId?: string, options?: OfficeServerRequestOptions): Promise<{
    sessionId: string; cursor: number; revision: number; permissionGeneration: number; resyncRequired: boolean; events: SyncValue[]
  }> {
    const value = await this.request(`${this.unit(unitId)}/events?cursor=${syncInteger(cursor)}&waitMs=25000` + (sessionId ? `&sessionId=${encodeURIComponent(sessionId)}` : ''), 'GET', undefined, options)
    syncRecord(value); syncProtocol(value)
    if (value.unitId !== unitId || typeof value.resyncRequired !== 'boolean' || !Array.isArray(value.events) || value.events.length > 2048) {
      throw new OfficeServerError('PROTOCOL_INVALID', '后端事件页无效。')
    }
    return { sessionId: syncString(value.sessionId), cursor: syncInteger(value.cursor), revision: syncInteger(value.revision),
      permissionGeneration: syncInteger(value.permissionGeneration), resyncRequired: value.resyncRequired, events: value.events }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const controller of this.active) controller.abort(); this.active.clear() }
}
