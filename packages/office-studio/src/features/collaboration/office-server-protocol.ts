/** This protocol belongs to office-server. It is independent of Univer RPCs. */
export const OFFICE_SERVER_PROTOCOL = 1 as const
export type SyncValue = null | boolean | number | string | SyncValue[] | { [key: string]: SyncValue }
export type SyncRecord = { [key: string]: SyncValue }
export type SyncPathSegment = { kind: 'key'; value: string } | { kind: 'id'; value: string } | { kind: 'index'; value: number }
export type SyncPath = SyncPathSegment[]
export type SyncMutation =
  | { kind: 'set'; path: SyncPath; value: SyncValue }
  | { kind: 'remove'; path: SyncPath; nextId?: string | null }
  | { kind: 'insert'; path: SyncPath; beforeId?: string | null; value: SyncValue }
  | { kind: 'move'; path: SyncPath; fromPath?: SyncPath; id: string; beforeId?: string | null; nextId?: string | null }
  | { kind: 'text'; path: SyncPath; offset: number; delete: number; insert: string }
export interface SyncRequest {
  protocolVersion: 1; clientId: string; transactionId: string; baseServerRevision: number
  mutations: SyncMutation[]; label?: string | null
}
export interface SyncChangeset extends SyncRequest { unitId: string; userId: string; serverRevision: number; timestamp: number }
export interface SyncSnapshot { protocolVersion: 1; unitId: string; revision: number; model: SyncRecord; timestamp: number }
export interface SyncChangesetPage {
  protocolVersion: 1; unitId: string; afterRevision: number; revision: number; changesets: SyncChangeset[]; hasMore: boolean
}
export interface SyncVersion { revision: number; timestamp: number; userId?: string | null; label?: string | null }
export interface SyncVersionPage { protocolVersion: 1; unitId: string; revision: number; versions: SyncVersion[]; hasMore: boolean }
export const OFFICE_SERVER_ACTIONS = ['view', 'edit', 'copy', 'comment', 'chat', 'export', 'print', 'manage', 'restore'] as const
export type OfficeServerAction = typeof OFFICE_SERVER_ACTIONS[number]
export type OfficeServerPermissionScope = { kind: 'unit' } | { kind: 'path'; path: SyncPath } | { kind: 'sheet'; sheetId: string }
  | { kind: 'entity'; id: string } | { kind: 'range'; sheetId: string; startRow: number; endRow: number; startColumn: number; endColumn: number }
export interface OfficeServerGrant { grantId: string; userId: string; scope: OfficeServerPermissionScope; actions: OfficeServerAction[]; deny: boolean }
export interface OfficeServerPolicy {
  protocolVersion: 1; unitId: string; generation: number; grants: OfficeServerGrant[]; canManage: boolean
  capabilities: Record<OfficeServerAction, boolean>
  ownerUserId?: string
  /** Identity-level scope, independent of range grants (external guests). */
  actionCeiling?: OfficeServerAction[]
  validUntil?: number
}
export interface OfficeServerCommentRange { path: SyncPath; start: number; end: number }
export interface OfficeServerCommentAnchor {
  path: SyncPath
  start?: number | null
  end?: number | null
  additionalRanges?: OfficeServerCommentRange[]
  orphaned?: boolean
}
export interface OfficeServerComment {
  commentId: string; threadId: string; unitId: string; userId: string; body: string; anchor: OfficeServerCommentAnchor | null
  resolved: boolean; deleted: boolean; sourceRevision: number; createdAt: number; updatedAt: number
}
export interface OfficeServerCommentWrite {
  commentId: string; threadId?: string; body?: string; anchor?: OfficeServerCommentAnchor; resolved?: boolean; deleted?: boolean
  sourceRevision: number; expectedUpdatedAt?: number
}
export interface OfficeServerMedia { mediaId: string; unitId: string; mimeType: string; name: string; sha256: string; byteLength: number; createdAt: number }
export type OfficeJobKind = { kind: 'snapshot' } | { kind: 'revisionDiff'; fromRevision: number } | { kind: 'mediaManifest' }
export type OfficeJobStatus = 'queued' | 'running' | 'succeeded' | 'failed' | 'cancelled'
export interface OfficeServerFailure { code: string; message: string; details?: SyncValue; retryable: boolean }
export interface OfficeServerJob {
  protocolVersion: 1; jobId: string; unitId: string; userId: string; sourceRevision: number; kind: OfficeJobKind
  status: OfficeJobStatus; stage: string; completed: number; total: number | null; attempt: number; cancelRequested: boolean
  createdAt: number; updatedAt: number; resultMediaId: string | null; error: OfficeServerFailure | null
}
export class OfficeServerError extends Error {
  readonly code: string;
  readonly status: number;
  readonly retryable: boolean;
  readonly details?: SyncValue;
  constructor(code: string, message: string, status = 0, retryable = false, details?: SyncValue) {
    super(message);
    this.code = code; this.status = status; this.retryable = retryable; this.details = details;
     this.name = 'OfficeServerError'
  }
}
export function syncRecord(value: unknown, name = '服务器响应'): asserts value is SyncRecord {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new OfficeServerError('PROTOCOL_INVALID', `${name}必须为对象。`)
}
export function syncInteger(value: unknown, name = '版本'): number {
  if (!Number.isSafeInteger(value) || typeof value !== 'number' || value < 0) throw new OfficeServerError('PROTOCOL_INVALID', `${name}必须为非负安全整数。`)
  return value
}
export function syncString(value: unknown, name = '标识'): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || /[\u0000-\u001f\u007f]/.test(value)) throw new OfficeServerError('PROTOCOL_INVALID', `${name}无效。`)
  return value
}
export function syncIdentity(value: unknown, name = '身份'): string {
  const id = syncString(value, name)
  if (new TextEncoder().encode(id).byteLength > 256) throw new OfficeServerError('PROTOCOL_INVALID', `${name}超过256字节。`)
  return id
}
export function syncProtocol(value: SyncRecord): void {
  if (value.protocolVersion !== OFFICE_SERVER_PROTOCOL) throw new OfficeServerError('PROTOCOL_VERSION', '后端协议与客户端不匹配。')
}
export function cloneSyncValue(value: unknown, maxBytes = 128 * 1024 * 1024): SyncValue {
  let nodes = 0
  const visit = (item: unknown, depth: number): SyncValue => {
    if (++nodes > 2_000_000 || depth > 128) throw new OfficeServerError('RESOURCE_LIMIT', '同步内容超过节点或嵌套预算。')
    if (item === null || typeof item === 'string' || typeof item === 'boolean') return item
    if (typeof item === 'number' && Number.isFinite(item)) return item
    if (Array.isArray(item)) return item.map(child => visit(child, depth + 1))
    if (!item || typeof item !== 'object') throw new OfficeServerError('PROTOCOL_INVALID', '同步内容必须是有限 JSON。')
    const result: SyncRecord = Object.create(null) as SyncRecord
    for (const [key, child] of Object.entries(item)) {
      if (new TextEncoder().encode(key).byteLength > 4096 || ['__proto__', 'constructor', 'prototype'].includes(key)) throw new OfficeServerError('PROTOCOL_INVALID', '同步属性名超过预算或不是可移植属性。')
      // Canonical model fields may be optional; JSON object encoding omits them.
      if (child !== undefined) result[key] = visit(child, depth + 1)
    }
    return result
  }
  const result = visit(value, 0)
  if (new TextEncoder().encode(JSON.stringify(result)).byteLength > maxBytes) throw new OfficeServerError('RESOURCE_LIMIT', '同步内容超过字节预算。')
  return result
}
export function decodeSyncPath(value: unknown): SyncPath {
  if (!Array.isArray(value) || !value.length || value.length > 128) throw new OfficeServerError('PROTOCOL_INVALID', '变更路径无效。')
  return value.map((segment): SyncPathSegment => {
    syncRecord(segment, '路径段')
    if (segment.kind === 'index') return { kind: 'index', value: syncInteger(segment.value, '索引') }
    if (segment.kind !== 'key' && segment.kind !== 'id') throw new OfficeServerError('PROTOCOL_INVALID', '路径段类型无效。')
    const key = syncString(segment.value, '路径值')
    if (new TextEncoder().encode(key).byteLength > 4096 || ['__proto__', 'constructor', 'prototype'].includes(key)) throw new OfficeServerError('PROTOCOL_INVALID', '路径属性或身份无效。')
    return { kind: segment.kind, value: key }
  })
}
export function decodeSyncMutation(value: unknown): SyncMutation {
  syncRecord(value, '变更')
  const path = decodeSyncPath(value.path)
  switch (value.kind) {
    case 'set': return { kind: 'set', path, value: cloneSyncValue(value.value) }
    case 'remove': return { kind: 'remove', path, ...(value.nextId == null ? {} : { nextId: syncString(value.nextId) }) }
    case 'insert': return { kind: 'insert', path, value: cloneSyncValue(value.value), ...(value.beforeId == null ? {} : { beforeId: syncString(value.beforeId) }) }
    case 'move': return { kind: 'move', path, id: syncString(value.id),
      ...(value.fromPath == null ? {} : { fromPath: decodeSyncPath(value.fromPath) }),
      ...(value.beforeId == null ? {} : { beforeId: syncString(value.beforeId) }),
      ...(value.nextId == null ? {} : { nextId: syncString(value.nextId) }) }
    case 'text':
      if (typeof value.insert !== 'string') throw new OfficeServerError('PROTOCOL_INVALID', '文字变更缺少字符串。')
      return { kind: 'text', path, offset: syncInteger(value.offset, '文本位置'), delete: syncInteger(value.delete, '删除长度'), insert: value.insert }
    default: throw new OfficeServerError('PROTOCOL_INVALID', '未知变更类型。')
  }
}
export function decodeSyncRequest(value: unknown): SyncRequest {
  syncRecord(value, '请求'); syncProtocol(value)
  if (!Array.isArray(value.mutations) || value.mutations.length > 100_000) throw new OfficeServerError('RESOURCE_LIMIT', '变更数量超过预算。')
  if (value.label != null && (typeof value.label !== 'string' || new TextEncoder().encode(value.label).byteLength > 1024)) throw new OfficeServerError('PROTOCOL_INVALID', '变更标签无效。')
  return { protocolVersion: 1, clientId: syncIdentity(value.clientId), transactionId: syncIdentity(value.transactionId),
    baseServerRevision: syncInteger(value.baseServerRevision), mutations: value.mutations.map(decodeSyncMutation),
    ...(value.label == null ? {} : { label: value.label }) }
}
export function decodeSyncChangeset(value: unknown): SyncChangeset {
  const request = decodeSyncRequest(value); syncRecord(value)
  return { ...request, unitId: syncIdentity(value.unitId), userId: syncIdentity(value.userId), serverRevision: syncInteger(value.serverRevision), timestamp: syncInteger(value.timestamp, '时间') }
}
export function decodeSyncSnapshot(value: unknown): SyncSnapshot {
  syncRecord(value); syncProtocol(value)
  const model = cloneSyncValue(value.model); syncRecord(model, '快照模型')
  const unitId = syncIdentity(value.unitId)
  if (model.id !== unitId || !['workbook', 'document', 'pdf'].includes(String(model.kind))) throw new OfficeServerError('PROTOCOL_INVALID', '快照身份或产品类型不匹配。')
  return { protocolVersion: 1, unitId, revision: syncInteger(value.revision), model, timestamp: syncInteger(value.timestamp, '时间') }
}
export function decodeSyncPage(value: unknown): SyncChangesetPage {
  syncRecord(value); syncProtocol(value)
  if (!Array.isArray(value.changesets) || value.changesets.length > 1000 || typeof value.hasMore !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '增量分页无效。')
  return { protocolVersion: 1, unitId: syncString(value.unitId), afterRevision: syncInteger(value.afterRevision), revision: syncInteger(value.revision),
    changesets: value.changesets.map(decodeSyncChangeset), hasMore: value.hasMore }
}
export function decodeOfficeServerJob(value: unknown): OfficeServerJob {
  syncRecord(value); syncProtocol(value); syncRecord(value.kind, '作业类型')
  let kind: OfficeJobKind
  if (value.kind.kind === 'revisionDiff') kind = { kind: 'revisionDiff', fromRevision: syncInteger(value.kind.fromRevision) }
  else if (value.kind.kind === 'snapshot' || value.kind.kind === 'mediaManifest') kind = { kind: value.kind.kind }
  else throw new OfficeServerError('PROTOCOL_INVALID', '未知同步作业类型。')
  const status = value.status
  if (status !== 'queued' && status !== 'running' && status !== 'succeeded' && status !== 'failed' && status !== 'cancelled') throw new OfficeServerError('PROTOCOL_INVALID', '作业状态无效。')
  if (typeof value.stage !== 'string' || typeof value.cancelRequested !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '作业进度无效。')
  let error: OfficeServerFailure | null = null
  if (value.error != null) {
    syncRecord(value.error, '作业错误')
    error = { code: syncString(value.error.code), message: syncString(value.error.message, '错误信息'), retryable: value.error.retryable === true,
      ...(value.error.details === undefined ? {} : { details: cloneSyncValue(value.error.details) }) }
  }
  return { protocolVersion: 1, jobId: syncString(value.jobId), unitId: syncString(value.unitId), userId: syncString(value.userId),
    sourceRevision: syncInteger(value.sourceRevision), kind, status, stage: value.stage, completed: syncInteger(value.completed),
    total: value.total == null ? null : syncInteger(value.total), attempt: syncInteger(value.attempt), cancelRequested: value.cancelRequested,
    createdAt: syncInteger(value.createdAt), updatedAt: syncInteger(value.updatedAt), resultMediaId: value.resultMediaId == null ? null : syncString(value.resultMediaId), error }
}
export function decodeOfficeServerPolicy(value: unknown): OfficeServerPolicy {
  syncRecord(value); syncProtocol(value)
  if (!Array.isArray(value.grants) || value.grants.length > 10_000 || typeof value.canManage !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '权限策略无效。')
  const names = new Set<string>(), grants: OfficeServerGrant[] = value.grants.map(item => {
    syncRecord(item); syncRecord(item.scope)
    const grantId = syncString(item.grantId), userId = syncString(item.userId)
    if (names.has(grantId) || !Array.isArray(item.actions) || !item.actions.length || typeof item.deny !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '权限规则无效或重复。')
    names.add(grantId)
    const actions: OfficeServerAction[] = item.actions.map(action => { if (!OFFICE_SERVER_ACTIONS.some(name => name === action)) throw new OfficeServerError('PROTOCOL_INVALID', '未知权限动作。'); return action as OfficeServerAction })
    let scope: OfficeServerPermissionScope
    switch (item.scope.kind) {
      case 'unit': scope = { kind: 'unit' }; break
      case 'sheet': scope = { kind: 'sheet', sheetId: syncString(item.scope.sheetId) }; break
      case 'entity': scope = { kind: 'entity', id: syncString(item.scope.id) }; break
      case 'path': scope = { kind: 'path', path: decodeSyncMutation({ kind: 'remove', path: item.scope.path }).path }; break
      case 'range': {
        const startRow = syncInteger(item.scope.startRow), endRow = syncInteger(item.scope.endRow), startColumn = syncInteger(item.scope.startColumn), endColumn = syncInteger(item.scope.endColumn)
        if (startRow > endRow || startColumn > endColumn || endRow > 1_048_575 || endColumn > 16_383) throw new OfficeServerError('PROTOCOL_INVALID', '权限范围越界。')
        scope = { kind: 'range', sheetId: syncString(item.scope.sheetId), startRow, endRow, startColumn, endColumn }; break
      }
      default: throw new OfficeServerError('PROTOCOL_INVALID', '未知权限范围。')
    }
    return { grantId, userId, actions, scope, deny: item.deny }
  })
  const rawCapabilities = value.capabilities; syncRecord(rawCapabilities, '权限能力')
  let actionCeiling: OfficeServerAction[] | undefined
  const validUntil = value.validUntil == null ? undefined : syncInteger(value.validUntil, '权限期限')
  if (validUntil !== undefined && validUntil > 8_640_000_000_000_000) throw new OfficeServerError('PROTOCOL_INVALID', '权限期限无效。')
  if (value.actionCeiling != null) {
    if (!Array.isArray(value.actionCeiling) || new Set(value.actionCeiling).size !== value.actionCeiling.length
      || value.actionCeiling.some(action => !OFFICE_SERVER_ACTIONS.includes(action as OfficeServerAction))) throw new OfficeServerError('PROTOCOL_INVALID', '身份权限上限无效。')
    actionCeiling = [...value.actionCeiling] as OfficeServerAction[]
  }
  const capabilities = Object.fromEntries(OFFICE_SERVER_ACTIONS.map(action => {
    if (action === 'chat' && rawCapabilities.chat === undefined) return [action, false]
    if (typeof rawCapabilities[action] !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '权限能力缺少动作。')
    if (rawCapabilities[action] && actionCeiling && !actionCeiling.includes(action)) throw new OfficeServerError('PROTOCOL_INVALID', '权限能力超出身份允许范围。')
    return [action, rawCapabilities[action]]
  })) as Record<OfficeServerAction, boolean>
  return { protocolVersion: 1, unitId: syncString(value.unitId), generation: syncInteger(value.generation), grants, canManage: value.canManage, capabilities,
    ...(actionCeiling ? { actionCeiling } : {}),
    ...(validUntil === undefined ? {} : { validUntil }),
    ...(value.ownerUserId === undefined ? {} : { ownerUserId: syncString(value.ownerUserId) }) }
}
export function decodeOfficeServerComment(value: unknown): OfficeServerComment {
  syncRecord(value)
  if (typeof value.body !== 'string' || typeof value.resolved !== 'boolean' || typeof value.deleted !== 'boolean') throw new OfficeServerError('PROTOCOL_INVALID', '评论内容无效。')
  let anchor: OfficeServerCommentAnchor | null = null
  if (value.anchor != null) {
    syncRecord(value.anchor)
    const start = value.anchor.start == null ? undefined : syncInteger(value.anchor.start)
    const end = value.anchor.end == null ? undefined : syncInteger(value.anchor.end)
    if ((start === undefined) !== (end === undefined) || start !== undefined && end !== undefined && start > end) {
      throw new OfficeServerError('PROTOCOL_INVALID', '评论范围无效。')
    }
    const rawRanges = value.anchor.additionalRanges
    if (rawRanges !== undefined && (!Array.isArray(rawRanges) || rawRanges.length > 255 || start === undefined || end === undefined)) {
      throw new OfficeServerError('PROTOCOL_INVALID', '评论范围无效。')
    }
    const additionalRanges = rawRanges?.map(item => {
      syncRecord(item)
      const start = syncInteger(item.start), end = syncInteger(item.end)
      if (start > end) throw new OfficeServerError('PROTOCOL_INVALID', '评论范围无效。')
      return { path: decodeSyncMutation({ kind: 'remove', path: item.path }).path, start, end }
    })
    anchor = { path: decodeSyncMutation({ kind: 'remove', path: value.anchor.path }).path,
      ...(start === undefined ? {} : { start, end }),
      ...(additionalRanges?.length ? { additionalRanges } : {}),
      ...(typeof value.anchor.orphaned === 'boolean' ? { orphaned: value.anchor.orphaned } : {}) }
  }
  return { commentId: syncString(value.commentId), threadId: syncString(value.threadId), unitId: syncString(value.unitId), userId: syncString(value.userId), body: value.body,
    anchor, resolved: value.resolved, deleted: value.deleted, sourceRevision: syncInteger(value.sourceRevision), createdAt: syncInteger(value.createdAt), updatedAt: syncInteger(value.updatedAt) }
}
