import type { OfficeStudio } from './office-studio'
import type { DocumentModel, DocumentPermissionAction, DocumentPermissionRule } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { bodyRecord } from './document-body-style'
import { assertDocumentBodySerializable } from './document-body-codec'
import { resolveDocumentPermission, validateDocumentPermissionRules } from '../features/document/permissions/document-permissions'
import { resolveDocumentPermissionObject } from './document-permission-objects'

export const SET_DOCUMENT_PERMISSION_COMMAND = 'doc.command.set-permission'
export const SET_DOCUMENT_PERMISSIONS_COMMAND = 'doc.command.set-permissions'
export type DocumentUnitPermissionAction = 1 | 3 | 5 | 6 | 8 | 'edit' | 'print' | 'comment' | 'copy' | 'export'
export interface DocumentPermissionCollaborator { id: string; role: number; subject?: { userID: string; [key: string]: unknown } }
export interface DocumentObjectPermissionPolicy {
  edit: 'all' | 'owner' | 'members'
  collaborators: DocumentPermissionCollaborator[]
  strategies: Array<{ action: DocumentUnitPermissionAction; role: number }>
}
export interface DocumentObjectPermissionChange { objectId: string; policy: DocumentObjectPermissionPolicy | null }
export interface DocumentObjectPermissionBatchResult { succeeded: string[]; failed: Array<{ objectId: string; error: unknown }>; refreshError?: unknown }
export interface DocumentPermissionCommandParams { unitId: string; objectId: string; action: DocumentUnitPermissionAction; value: boolean; policy?: DocumentObjectPermissionPolicy; remove?: boolean }
export interface DocumentPermissionsCommandParams { unitId: string; changes: DocumentObjectPermissionChange[] }

const ACTIONS: Record<string, DocumentPermissionAction> = { 1: 'edit', 3: 'print', 5: 'comment', 6: 'copy', 8: 'export',
  edit: 'edit', print: 'print', comment: 'comment', copy: 'copy', export: 'export' }
const memberSources = new WeakMap<OfficeStudio, Map<string, () => readonly DocumentPermissionCollaborator[]>>()

/** Local collaboration adapters provide their actual Unit member directory.
 * Presence is intentionally insufficient: offline members remain collaborators. */
export function bindDocumentPermissionMembers(api: OfficeStudio, unitId: string, resolve: () => readonly DocumentPermissionCollaborator[]): { dispose(): void } {
  if (!api.getDocumentModel(unitId) || typeof resolve !== 'function') throw new TypeError('文档权限成员源无效。')
  let sources = memberSources.get(api)
  if (!sources) { sources = new Map(); memberSources.set(api, sources) }
  sources.set(unitId, resolve)
  return { dispose: () => { if (sources!.get(unitId) === resolve) sources!.delete(unitId) } }
}

function permissionAction(action: DocumentUnitPermissionAction): DocumentPermissionAction {
  const value = ACTIONS[String(action)]
  if (!value) throw new TypeError('不支持的公开文档权限操作。')
  return value
}
function requireModel(api: OfficeStudio, unitId: string): DocumentModel {
  const model = api.getDocumentModel(unitId)
  if (!model) throw new RangeError(`Document not found: ${unitId}`)
  return model
}
function members(api: OfficeStudio, model: DocumentModel): readonly DocumentPermissionCollaborator[] {
  const resolved = memberSources.get(api)?.get(model.id ?? '')?.(), stored = model.metadata?.documentCollaborators
  const values = resolved ?? (Array.isArray(stored) ? stored : [])
  if (!Array.isArray(values) || values.length > 10000) throw new TypeError('文档协作成员名册无效。')
  for (const value of values) if (!value || typeof value !== 'object' || typeof value.id !== 'string' || !value.id.trim()
    || ![0, 1, 2].includes(value.role) || value.subject !== undefined && (typeof value.subject !== 'object' || typeof value.subject.userID !== 'string')) throw new TypeError('文档协作成员记录无效。')
  return values as DocumentPermissionCollaborator[]
}
function checkedPolicy(api: OfficeStudio, model: DocumentModel, policy: DocumentObjectPermissionPolicy, unit = false): DocumentObjectPermissionPolicy {
  assertDocumentBodySerializable(policy)
  if (!policy || !['all', 'owner', 'members'].includes(policy.edit) || !Array.isArray(policy.collaborators) || !Array.isArray(policy.strategies)
    || policy.strategies.some(strategy => !strategy || ![0, 1, 2].includes(strategy.role) || !ACTIONS[String(strategy.action)] || !unit && permissionAction(strategy.action) !== 'edit')) throw new TypeError('公开文档对象权限策略无效。')
  const directory = members(api, model), known = new Map(directory.map(member => [member.id, member]))
  const ids = new Set<string>()
  for (const collaborator of policy.collaborators) {
    if (!collaborator || typeof collaborator.id !== 'string' || ids.has(collaborator.id)) throw new TypeError('权限成员身份重复或无效。')
    const stored = known.get(collaborator.id)
    if (!stored || stored.role !== collaborator.role || (stored.subject?.userID ?? stored.id) !== (collaborator.subject?.userID ?? collaborator.id)) throw new RangeError('权限成员必须来自当前文档的既有成员名册。')
    ids.add(collaborator.id)
  }
  if (policy.edit === 'members' && !policy.collaborators.length) throw new RangeError('成员权限至少需要一位既有协作者。')
  return cloneModel(policy)
}
function prefix(objectId: string, action: DocumentPermissionAction): string { return `public-doc-permission:${encodeURIComponent(objectId)}:${action}:` }

function preparePoint(api: OfficeStudio, model: DocumentModel, rules: readonly DocumentPermissionRule[], input: DocumentPermissionCommandParams): DocumentPermissionRule[] {
  const action = permissionAction(input.action), object = resolveDocumentPermissionObject(model, input.objectId), unit = input.objectId === input.unitId
  if (!unit && action !== 'edit') throw new TypeError('文档子对象权限仅支持 Edit。')
  const idPrefix = prefix(object.canonicalObjectId, action), result = rules.filter(rule => !rule.id.startsWith(idPrefix)).map(rule => cloneModel(rule))
  if (input.remove) {
    if (unit) throw new TypeError('文件权限不能通过子对象移除操作清理。')
    return result
  }
  const scope = unit ? 'document' : object.target!.scope, target = unit ? {} : { targetId: object.target!.id }
  const base = { scope, ...target, action, userIds: [] } as Omit<DocumentPermissionRule, 'id' | 'effect'>
  if (input.policy) {
    const policy = checkedPolicy(api, model, input.policy, unit)
    const allowed = policy.edit === 'all' ? undefined : policy.edit === 'owner' ? [api.permissionAdminUserId]
      : [...new Set([api.permissionAdminUserId, ...policy.collaborators.filter(member => member.role >= 1).map(member => member.subject?.userID ?? member.id)])]
    if (allowed) result.push({ ...base, id: idPrefix + 'deny', effect: 'deny', exceptUserIds: allowed })
    result.push({ ...base, id: idPrefix + 'allow', effect: 'allow', userIds: allowed ?? [] })
    for (const strategy of policy.strategies) {
      const currentAction = permissionAction(strategy.action)
      if (currentAction === action) continue
      result.push({ ...base, action: currentAction, id: prefix(object.canonicalObjectId, currentAction) + 'strategy', effect: 'allow',
        userIds: strategy.role === 2 ? [api.permissionAdminUserId] : [] })
    }
  } else result.push({ ...base, id: idPrefix + 'point', effect: input.value ? 'allow' : 'deny' })
  validateDocumentPermissionRules(result)
  return result
}

export function captureDocumentPermissionCommandTarget(api: OfficeStudio, commandId: string, raw: unknown): { unitId: string; assertCurrent(): void } {
  assertDocumentBodySerializable(raw)
  const input = bodyRecord(raw)
  if (typeof input.unitId !== 'string' || !input.unitId.trim()) throw new TypeError('文档权限命令需要 unitId。')
  const unitId = input.unitId, model = requireModel(api, unitId), revision = api.getDocumentRevision(unitId)
  const generation = api.editor.history.captureSavepoint(unitId).generation, history = api.editor.history.units[unitId]
  const signature = JSON.stringify(raw), user = api.currentUserId
  if (commandId !== SET_DOCUMENT_PERMISSION_COMMAND && commandId !== SET_DOCUMENT_PERMISSIONS_COMMAND) throw new TypeError('未知文档权限命令。')
  return { unitId, assertCurrent: () => {
    if (api.getDocumentModel(unitId) !== model || api.getDocumentRevision(unitId) !== revision || api.currentUserId !== user
      || api.editor.history.captureSavepoint(unitId).generation !== generation || api.editor.history.units[unitId] !== history
      || JSON.stringify(raw) !== signature) throw new RangeError('文档权限命令的对象、用户、参数或历史已改变。')
  } }
}

/** Commands commit through the existing permission administrator/history path.
 * No provider SDK, Authz service or parallel permission store is introduced. */
export function registerDocumentPermissionCommands(api: OfficeStudio): void {
  api.registerCommand<DocumentPermissionCommandParams, boolean>(SET_DOCUMENT_PERMISSION_COMMAND, input => {
    assertDocumentBodySerializable(input)
    if (!input || typeof input.unitId !== 'string' || typeof input.objectId !== 'string' || typeof input.value !== 'boolean'
      || input.remove !== undefined && typeof input.remove !== 'boolean') throw new TypeError('文档权限命令参数无效。')
    if (api.currentUserId !== api.permissionAdminUserId) throw new Error('只有文档权限管理员可以更新权限。')
    const model = requireModel(api, input.unitId), rules = preparePoint(api, model, model.permissionRules ?? [], input)
    api.commitDocumentPermissionRules(input.unitId, rules)
    return true
  })
  api.registerCommand<DocumentPermissionsCommandParams, DocumentObjectPermissionBatchResult>(SET_DOCUMENT_PERMISSIONS_COMMAND, input => {
    assertDocumentBodySerializable(input)
    if (!input || typeof input.unitId !== 'string' || !Array.isArray(input.changes) || !input.changes.length
      || new Set(input.changes.map(change => change?.objectId)).size !== input.changes.length) throw new TypeError('文档对象权限批次必须非空且目标唯一。')
    if (api.currentUserId !== api.permissionAdminUserId) throw new Error('只有文档权限管理员可以更新权限。')
    const model = requireModel(api, input.unitId)
    let rules = cloneModel(model.permissionRules ?? [])
    for (const change of input.changes) {
      if (!change || typeof change.objectId !== 'string' || change.objectId === input.unitId) throw new TypeError('批次仅支持本文件的子对象。')
      if (change.policy !== null) checkedPolicy(api, model, change.policy)
      rules = preparePoint(api, model, rules, { unitId: input.unitId, objectId: change.objectId, action: 1, value: true,
        ...(change.policy === null ? { remove: true } : { policy: change.policy }) })
    }
    api.commitDocumentPermissionRules(input.unitId, rules)
    return { succeeded: input.changes.map(change => change.objectId), failed: [] }
  })
}

export class FDocumentPermission {
  private readonly api: OfficeStudio
  private readonly unitId: string
  constructor(api: OfficeStudio, unitId: string) {
    this.api = api
    this.unitId = unitId
  }
  async setPoint(action: DocumentUnitPermissionAction, value: boolean): Promise<void> {
    if (!await this.api.executeCommand(SET_DOCUMENT_PERMISSION_COMMAND, { unitId: this.unitId, objectId: this.unitId, action, value })) throw new Error('Document permission command was cancelled')
  }
  getPoint(action: DocumentUnitPermissionAction): boolean {
    return resolveDocumentPermission(requireModel(this.api, this.unitId).permissionRules ?? [], { documentId: this.unitId, userId: this.api.currentUserId }, permissionAction(action)).allowed
  }
  async setEditable(editable = true): Promise<void> { await this.setPoint(1, editable) }
  async setReadOnly(): Promise<void> { await this.setEditable(false) }
  canEdit(): boolean { return this.getPoint(1) }
  async setObjectPermissions(changes: DocumentObjectPermissionChange[]): Promise<DocumentObjectPermissionBatchResult> {
    return this.api.executeCommand<DocumentPermissionsCommandParams, DocumentObjectPermissionBatchResult>(SET_DOCUMENT_PERMISSIONS_COMMAND, { unitId: this.unitId, changes })
  }
}

export class FDocumentObjectPermission {
  private readonly api: OfficeStudio
  private readonly unitId: string
  private readonly objectId: string
  constructor(api: OfficeStudio, unitId: string, objectId: string) {
    this.api = api
    this.unitId = unitId
    this.objectId = objectId
  }
  async setEditable(editable = true): Promise<void> {
    if (!await this.api.executeCommand(SET_DOCUMENT_PERMISSION_COMMAND, { unitId: this.unitId, objectId: this.objectId, action: 1, value: editable })) throw new Error('Document object permission command was cancelled')
  }
  async setReadOnly(): Promise<void> { await this.setEditable(false) }
  canEdit(): boolean {
    const model = requireModel(this.api, this.unitId), object = resolveDocumentPermissionObject(model, this.objectId)
    return resolveDocumentPermission(model.permissionRules ?? [], { documentId: this.unitId, userId: this.api.currentUserId }, 'edit', object.targets).allowed
  }
}
