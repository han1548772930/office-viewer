import type { DocumentModel } from '../../../domain/model'
import { assertDocumentOformFieldRole } from '../permissions/document-oform-field-roles'
import { cloneModel } from '../../../domain/serialization'
import { assertDocumentPermission, permissionTargetsForBlock, type DocumentPermissionContext } from '../permissions/document-permissions'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'

const attributes = ['edit', 'enforcement', 'formatting', 'algorithmName', 'hashValue', 'saltValue', 'spinCount',
  'cryptProviderType', 'cryptAlgorithmClass', 'cryptAlgorithmType', 'cryptAlgorithmSid', 'cryptSpinCount', 'cryptProvider',
  'algIdExt', 'algIdEx', 'algIdExtSource', 'cryptProviderTypeExt', 'cryptProviderTypeExtSource', 'hash', 'salt'] as const

/** Word settings attributes are retained as authored, independently of trackRevisions. */
export type NativeDocumentReviewProtection = Partial<Record<typeof attributes[number], string>>
export const DOCUMENT_PROTECTION_MODES = ['trackedChanges', 'readOnly', 'comments', 'forms'] as const
export type DocumentProtectionMode = typeof DOCUMENT_PROTECTION_MODES[number]
export type DocumentProtectionOperation = 'edit' | 'comment' | 'fillForm' | 'changeTracking'
export type RestrictedDocumentMutationKind = 'comment' | 'form'

type SettingsOwner = Pick<DocumentModel, 'metadata'>
const key = 'documentReviewProtection'
const utf8 = new TextEncoder()
const active = (value?: string) => value === '1' || value === 'true' || value === 'on'
export const DOCUMENT_REVIEW_ONLY_ERROR = '此文档仅允许记录修订。请先解除仅审阅保护。'

export function normalizeNativeDocumentReviewProtection(value: unknown): NativeDocumentReviewProtection {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('原生文档保护设置无效。')
  const result: NativeDocumentReviewProtection = {}
  for (const [name, item] of Object.entries(value)) {
    if (!attributes.some(attribute => attribute === name) || typeof item !== 'string' || item.length > 4096 || item.length > 1024 && utf8.encode(item).length > 4096
      || (name === 'formatting' || name === 'enforcement') && !active(item) && !['0', 'false', 'off'].includes(item)) {
      throw new TypeError('原生文档保护属性无效。')
    }
    result[name as keyof NativeDocumentReviewProtection] = item
  }
  return result
}

export function nativeDocumentReviewProtection(model: SettingsOwner): NativeDocumentReviewProtection | undefined {
  const value = model.metadata?.[key]
  if (value !== undefined) return normalizeNativeDocumentReviewProtection(value)
}

export function setNativeDocumentReviewProtection(model: SettingsOwner, value: NativeDocumentReviewProtection | undefined): void {
  if (value !== undefined) model.metadata = { ...model.metadata, [key]: normalizeNativeDocumentReviewProtection(value) }
  else if (model.metadata && Object.hasOwn(model.metadata, key)) delete model.metadata[key]
}

/** Behavior reference: ONLYOFFICE/web-apps f79972a400c3a696490094961772d1f86fac1b82,
 * apps/documenteditor/main/app/controller/DocProtection.js, applyRestrictions (AGPL v3 with upstream additional terms).
 * The coordinator below uses this project's permissions and transactions. Keep the native
 * value intact for DOCX; an unknown enforced mode cannot grant edit access. */
export function effectiveNativeDocumentProtectionMode(model: SettingsOwner): DocumentProtectionMode | undefined {
  const settings = nativeDocumentReviewProtection(model)
  if (!hasEnforcedNativeDocumentProtection(settings)) return undefined
  const mode = settings?.edit
  return DOCUMENT_PROTECTION_MODES.find(known => known === mode) ?? 'readOnly'
}

/** Apply this native constraint in addition to the host's permission rules. */
export function nativeDocumentProtectionAllows(model: SettingsOwner, operation: DocumentProtectionOperation): boolean {
  const mode = effectiveNativeDocumentProtectionMode(model)
  switch (mode) {
    case 'readOnly': return false
    case 'comments': return operation === 'comment'
    case 'forms': return operation === 'fillForm'
    case 'trackedChanges': return operation !== 'changeTracking'
    default: return true
  }
}

export function isDocumentReviewOnly(model: SettingsOwner): boolean {
  return effectiveNativeDocumentProtectionMode(model) === 'trackedChanges'
}

function nativeProtectionError(mode?: DocumentProtectionMode): Error {
  return new Error(mode === 'comments' ? '此文档仅允许评论。' : mode === 'forms' ? '此文档仅允许填写可编辑的表单控件。'
    : mode === 'trackedChanges' ? DOCUMENT_REVIEW_ONLY_ERROR : '此文档受到只读保护。')
}

export function assertNativeDocumentProtectionAllows(model: SettingsOwner, operation: DocumentProtectionOperation): void {
  if (!nativeDocumentProtectionAllows(model, operation)) throw nativeProtectionError(effectiveNativeDocumentProtectionMode(model))
}

export function hasEnforcedNativeDocumentProtection(value: NativeDocumentReviewProtection | undefined): boolean {
  // Word and ONLYOFFICE apply the configured mode unless enforcement is explicitly false.
  return !!value && (value.enforcement === undefined || active(value.enforcement))
    && (value.edit !== undefined && value.edit !== 'none' || active(value.formatting))
}

export function nativeDocumentReviewPasswordRequired(value: NativeDocumentReviewProtection | undefined): boolean {
  // Malformed/unknown credentials still require verification; never treat them as passwordless.
  return !!value && attributes.some(name => name !== 'edit' && name !== 'enforcement' && name !== 'formatting'
    && value[name] !== undefined)
}

export function assertDocumentReviewUnlocked(model: SettingsOwner): void {
  assertNativeDocumentProtectionAllows(model, 'changeTracking')
}

const authorized = new WeakMap<DocumentModel, Readonly<{ before?: NativeDocumentReviewProtection; after: NativeDocumentReviewProtection }>>()
const reconciled = new WeakMap<DocumentModel, DocumentModel>()

/** Used by the password-checked command before committing a detached draft. */
export function applyAuthorizedDocumentReviewProtection(candidate: DocumentModel, before: NativeDocumentReviewProtection | undefined,
  after: NativeDocumentReviewProtection): void {
  setNativeDocumentReviewProtection(candidate, after)
  authorized.set(candidate, { before, after })
}

/** Intended for the transaction coordinator to skip unrelated derived writes. */
export function hasAuthorizedDocumentProtectionSettingsChange(candidate: DocumentModel): boolean {
  return authorized.has(candidate)
}

/** The editing core checks settings even when called without a history publisher. */
export function assertDocumentReviewProtectionCandidateSettings(before: DocumentModel, after: DocumentModel): void {
  const previous = nativeDocumentReviewProtection(before), settings = nativeDocumentReviewProtection(after)
  if (equivalentModelData(previous, settings)) return
  const transition = authorized.get(after)
  if (!transition || !equivalentModelData(transition.before, previous) || !equivalentModelData(transition.after, settings)
    || !equivalentModelData(comparable(before, true), comparable(after, true), ['modified'])) {
    throw new Error('请通过文档保护命令修改原生设置。')
  }
}

/** Issued after capture and validation of the final protected edit candidate. */
export function noteDocumentReviewProtectionReconciled(base: DocumentModel, candidate: DocumentModel): void {
  reconciled.set(candidate, base)
}

function comparable(model: DocumentModel, ignoreNativeProtection = false): DocumentModel {
  const metadata = { ...model.metadata }
  delete metadata.documentZoomRatio
  if (ignoreNativeProtection) delete metadata[key]
  return { ...model, metadata: Object.keys(metadata).length ? metadata : undefined }
}

type RestrictedMutation = Readonly<{
  kind: RestrictedDocumentMutationKind; before: DocumentModel; after: DocumentModel; actor: DocumentPermissionContext
  formControlIds?: readonly string[]
}>
const restrictedMutations = new WeakMap<DocumentModel, RestrictedMutation>()

/** Internal to the concrete thread and form commands. Retain exact content,
 * including hidden metadata, so a later mutation cannot borrow the grant. */
export function noteRestrictedDocumentMutation(before: DocumentModel, after: DocumentModel, kind: RestrictedDocumentMutationKind,
  actor: DocumentPermissionContext, formControlIds?: ReadonlySet<string>): void {
  const mode = effectiveNativeDocumentProtectionMode(before)
  if (kind === 'comment') {
    assertNativeDocumentProtectionAllows(before, 'comment')
    if (!equivalentModelData(comparable(before), comparable(after), ['comments', 'modified'])) throw nativeProtectionError(mode)
  } else if (mode !== 'forms' || !formControlIds) throw nativeProtectionError(mode)
  restrictedMutations.set(after, { kind, before: cloneModel(before), after: cloneModel(after), actor: { ...actor },
    ...(formControlIds ? { formControlIds: [...formControlIds] } : {}) })
}

/** Only a registered mutation result is eligible for the restricted transaction path. */
export function restrictedDocumentMutationKind(candidate: DocumentModel): RestrictedDocumentMutationKind | undefined {
  return restrictedMutations.get(candidate)?.kind
}

export type DocumentReviewProtectionPublication = ((current: DocumentModel, next: DocumentModel,
  context?: DocumentPermissionContext) => void) & { readonly permission?: 'comment' }

function equivalentContent(before: DocumentModel, after: DocumentModel): boolean {
  return equivalentModelData(comparable(before), comparable(after), ['modified'])
}

function prepareRestrictedPublication(mutation: RestrictedMutation, settings: NativeDocumentReviewProtection | undefined): DocumentReviewProtectionPublication {
  const check: DocumentReviewProtectionPublication = (current, next, context) => {
    const mode = effectiveNativeDocumentProtectionMode(current)
    if (!context || context.readOnly || context.documentId !== mutation.actor.documentId || context.userId !== mutation.actor.userId
      || !equivalentModelData(settings, nativeDocumentReviewProtection(current))) throw nativeProtectionError(mode)
    const rules = current.permissionRules ?? []
    if (mutation.kind === 'comment') {
      assertNativeDocumentProtectionAllows(current, 'comment')
      const oldThreads = mutation.before.comments, newThreads = mutation.after.comments
      if (!equivalentModelData(comparable(current), comparable(next), ['comments', 'modified'])
        || !(equivalentModelData(current.comments, oldThreads) && equivalentModelData(next.comments, newThreads)
          || equivalentModelData(current.comments, newThreads) && equivalentModelData(next.comments, oldThreads))) throw nativeProtectionError(mode)
      const ids = new Set([...Object.keys(oldThreads ?? {}), ...Object.keys(newThreads ?? {})])
      const anchors = [...ids].filter(id => !equivalentModelData(oldThreads?.[id], newThreads?.[id]))
        .flatMap(id => [...(oldThreads?.[id]?.anchor ?? []), ...(newThreads?.[id]?.anchor ?? [])])
      assertDocumentPermission(rules, context, 'view', anchors.flatMap(anchor => permissionTargetsForBlock(current, anchor.blockId)))
      assertDocumentPermission(rules, context, 'comment')
    } else {
      if (mode !== 'forms' || !(equivalentContent(current, mutation.before) && equivalentContent(next, mutation.after)
        || equivalentContent(current, mutation.after) && equivalentContent(next, mutation.before))) throw nativeProtectionError(mode)
      for (const id of mutation.formControlIds ?? []) {
        const control = current.contentControls?.find(item => item.id === id)
        if (!control) throw nativeProtectionError(mode)
        assertDocumentOformFieldRole(current, control, context)
      }
      assertDocumentPermission(rules, context, 'view')
      assertDocumentPermission(rules, context, 'edit')
    }
  }
  return mutation.kind === 'comment' ? Object.assign(check, { permission: 'comment' as const }) : check
}

/** Bind snapshot replay to edits captured under the same lock. Protection
 * changes form a history boundary so savepoint state cannot be restored by
 * replaying a no-op that appears to undo the persisted setting. */
export function prepareDocumentReviewProtectionCommit(before: DocumentModel, after: DocumentModel,
  revisionBase = before): DocumentReviewProtectionPublication {
  assertDocumentReviewProtectionCandidateSettings(before, after)
  const previous = nativeDocumentReviewProtection(before), settings = nativeDocumentReviewProtection(after)
  const mode = effectiveNativeDocumentProtectionMode(before), reviewOnly = mode === 'trackedChanges'
  const mutation = restrictedMutations.get(after)
  restrictedMutations.delete(after)
  const transition = authorized.get(after)
  authorized.delete(after)
  const checkedBase = reconciled.get(after)
  reconciled.delete(after)
  if (mutation) {
    if (transition || revisionBase !== before || !equivalentContent(before, mutation.before) || !equivalentContent(after, mutation.after)
      || (mutation.kind === 'comment' ? !nativeDocumentProtectionAllows(before, 'comment') : mode !== 'forms')) throw nativeProtectionError(mode)
    return prepareRestrictedPublication(mutation, previous)
  }
  if (!transition && mode && mode !== 'trackedChanges' && !equivalentContent(before, after)) throw nativeProtectionError(mode)
  if (reviewOnly && !transition && (checkedBase !== revisionBase
    || revisionBase !== before && !equivalentModelData(comparable(before), comparable(revisionBase), ['modified']))) {
    throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  }
  let pendingTransition = transition !== undefined
  return (current, next) => {
    if (transition && !pendingTransition) throw new Error('请通过文档保护命令更改保护状态。')
    const live = nativeDocumentReviewProtection(current)
    if (pendingTransition) {
      if (!equivalentModelData(live, previous) || !equivalentModelData(nativeDocumentReviewProtection(next), settings)
        || !equivalentModelData(comparable(current, true), comparable(next, true), ['modified'])) throw new Error('文档保护已改变。')
      pendingTransition = false
      return
    }
    const currentMode = effectiveNativeDocumentProtectionMode(current)
    if (currentMode && (currentMode !== 'trackedChanges' || !reviewOnly || !equivalentModelData(live, previous))
      && !equivalentContent(current, next)) throw nativeProtectionError(currentMode)
    if (!equivalentModelData(live, nativeDocumentReviewProtection(next))) setNativeDocumentReviewProtection(next, live)
  }
}

/** Snapshots outside the trusted content history cannot prove a protected mutation. */
export function assertDocumentReviewProtectionPublication(current: DocumentModel, next: DocumentModel,
  publication?: DocumentReviewProtectionPublication, context?: DocumentPermissionContext): void {
  if (publication) { publication(current, next, context); return }
  if (!equivalentModelData(nativeDocumentReviewProtection(current), nativeDocumentReviewProtection(next))) {
    throw new Error('内容快照不能覆盖当前的原生文档保护设置。')
  }
  const mode = effectiveNativeDocumentProtectionMode(current)
  if (mode && !equivalentContent(current, next)) throw nativeProtectionError(mode)
}
