import { OfficeServerError, syncIdentity, syncInteger, syncProtocol, syncRecord, syncString } from './office-server-protocol'

export const OFFICE_EXTERNAL_ACTIONS = ['view', 'edit', 'copy', 'comment', 'chat', 'export', 'print'] as const
export type OfficeExternalAction = typeof OFFICE_EXTERNAL_ACTIONS[number]
export interface OfficeExternalAccess {
  accessId: string; unitId: string; userId: string; displayName: string; issuerId: string
  actions: OfficeExternalAction[]; expiresAt: number; acceptedAt: number | null; revoked: boolean; generation: number; createdAt: number
}
export interface OfficeExternalAccessCreate {
  requestId: string; token: string; displayName: string; actions: OfficeExternalAction[]; expiresAt: number
}
export interface OfficeExternalAccessUpdate { expectedGeneration: number; actions: OfficeExternalAction[]; expiresAt: number; revoked: boolean }
export interface OfficeServerIdentity { userId: string; displayName: string; externalAccess?: OfficeExternalAccess }
export interface OfficeDirectoryQuery { kind: 'info' | 'mention'; ids?: string[]; after?: string; search?: string }
export interface OfficeDirectoryMember { userId: string; displayName: string; external: boolean; available: boolean; role: 0 | 1 | 2 }
export interface OfficeDirectoryPage { members: OfficeDirectoryMember[]; nextAfter: string | null }

function invalid(): never { throw new OfficeServerError('PROTOCOL_INVALID', '外部访问或成员目录数据无效。') }
function timestamp(value: unknown): number { const result = syncInteger(value, '时间'); if (result > 8_640_000_000_000_000) invalid(); return result }
export function externalDisplayName(value: unknown): string {
  const name = syncString(value, '显示名称')
  if (name.length >= 128 || /[\u0080-\u009f\ud800-\udfff]/u.test(name)) invalid()
  return name
}
function actions(value: unknown): OfficeExternalAction[] {
  if (!Array.isArray(value) || !value.includes('view') || new Set(value).size !== value.length
    || value.some(action => !OFFICE_EXTERNAL_ACTIONS.includes(action))) invalid()
  return [...value] as OfficeExternalAction[]
}
export function decodeExternalAccess(value: unknown, unitId?: string): OfficeExternalAccess {
  syncRecord(value)
  if (unitId !== undefined && value.unitId !== unitId || typeof value.revoked !== 'boolean') invalid()
  return { accessId: syncIdentity(value.accessId), unitId: syncIdentity(value.unitId), userId: syncIdentity(value.userId),
    displayName: externalDisplayName(value.displayName), issuerId: syncIdentity(value.issuerId), actions: actions(value.actions),
    expiresAt: timestamp(value.expiresAt), acceptedAt: value.acceptedAt === null ? null : timestamp(value.acceptedAt), revoked: value.revoked,
    generation: syncInteger(value.generation), createdAt: timestamp(value.createdAt) }
}
export function decodeServerIdentity(value: unknown): OfficeServerIdentity {
  syncRecord(value); syncProtocol(value)
  const userId = syncIdentity(value.userId), externalAccess = value.externalAccess == null ? undefined : decodeExternalAccess(value.externalAccess)
  if (externalAccess && externalAccess.userId !== userId) invalid()
  return { userId, displayName: syncString(value.displayName, '用户名称'), ...(externalAccess ? { externalAccess } : {}) }
}
export function assertExternalCreate(value: OfficeExternalAccessCreate): void {
  syncRecord(value); syncIdentity(value.requestId); externalDisplayName(value.displayName); actions(value.actions); timestamp(value.expiresAt)
  if (typeof value.token !== 'string' || !/^[a-f\d]{64}$/i.test(value.token)) invalid()
}
export function assertExternalUpdate(value: OfficeExternalAccessUpdate): void {
  syncRecord(value); syncInteger(value.expectedGeneration); actions(value.actions); timestamp(value.expiresAt)
  if (typeof value.revoked !== 'boolean') invalid()
}
/** Caller retains this exact input for an uncertain request retry; secrets never enter a snapshot. */
export function createExternalAccessRequest(displayName: string, rights: OfficeExternalAction[], expiresAt: number): OfficeExternalAccessCreate {
  const token = Array.from(crypto.getRandomValues(new Uint8Array(32)), value => value.toString(16).padStart(2, '0')).join('')
  const input = { requestId: crypto.randomUUID(), token, displayName, actions: [...rights], expiresAt }
  assertExternalCreate(input); return input
}
export function decodeDirectoryPage(value: unknown, unitId: string, query: OfficeDirectoryQuery): OfficeDirectoryPage {
  syncRecord(value); syncProtocol(value)
  if (value.unitId !== unitId || !Array.isArray(value.members) || value.members.length > 100) invalid()
  const members = value.members.map(member => {
    syncRecord(member)
    if (typeof member.external !== 'boolean' || typeof member.available !== 'boolean'
      || query.kind === 'mention' && !member.available || ![0, 1, 2].includes(member.role as number)) invalid()
    const userId = syncIdentity(member.userId)
    if (query.ids?.length && !query.ids.includes(userId)) invalid()
    return { userId, displayName: syncString(member.displayName, '成员名称'), external: member.external, available: member.available, role: member.role as 0 | 1 | 2 }
  })
  if (new Set(members.map(member => member.userId)).size !== members.length) invalid()
  const nextAfter = value.nextAfter === null ? null : syncIdentity(value.nextAfter)
  if (nextAfter === query.after || nextAfter && query.ids?.length) invalid()
  return { members, nextAfter }
}
