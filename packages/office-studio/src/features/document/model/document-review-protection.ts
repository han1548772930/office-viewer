import type { DocumentModel } from '../../../domain/model'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'

const attributes = ['edit', 'enforcement', 'formatting', 'algorithmName', 'hashValue', 'saltValue', 'spinCount',
  'cryptProviderType', 'cryptAlgorithmClass', 'cryptAlgorithmType', 'cryptAlgorithmSid', 'cryptSpinCount', 'cryptProvider',
  'algIdExt', 'algIdEx', 'algIdExtSource', 'cryptProviderTypeExt', 'cryptProviderTypeExtSource', 'hash', 'salt'] as const

/** Word settings attributes are retained as authored, independently of trackRevisions. */
export type NativeDocumentReviewProtection = Partial<Record<typeof attributes[number], string>>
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

export function isDocumentReviewOnly(model: SettingsOwner): boolean {
  const value = nativeDocumentReviewProtection(model)
  return value?.edit === 'trackedChanges' && hasEnforcedNativeDocumentProtection(value)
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
  if (isDocumentReviewOnly(model)) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
}

const authorized = new WeakMap<DocumentModel, Readonly<{ before?: NativeDocumentReviewProtection; after: NativeDocumentReviewProtection }>>()
const reconciled = new WeakMap<DocumentModel, DocumentModel>()

/** Used by the password-checked command before committing a detached draft. */
export function applyAuthorizedDocumentReviewProtection(candidate: DocumentModel, before: NativeDocumentReviewProtection | undefined,
  after: NativeDocumentReviewProtection): void {
  setNativeDocumentReviewProtection(candidate, after)
  authorized.set(candidate, { before, after })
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

export type DocumentReviewProtectionPublication = (current: DocumentModel, next: DocumentModel) => void

/** Bind snapshot replay to edits captured under the same lock. Protection
 * changes form a history boundary so savepoint state cannot be restored by
 * replaying a no-op that appears to undo the persisted setting. */
export function prepareDocumentReviewProtectionCommit(before: DocumentModel, after: DocumentModel,
  revisionBase = before): DocumentReviewProtectionPublication {
  assertDocumentReviewProtectionCandidateSettings(before, after)
  const previous = nativeDocumentReviewProtection(before), settings = nativeDocumentReviewProtection(after)
  const reviewOnly = isDocumentReviewOnly(before)
  const transition = authorized.get(after)
  authorized.delete(after)
  const checkedBase = reconciled.get(after)
  reconciled.delete(after)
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
    if (isDocumentReviewOnly(current) && (!reviewOnly || !equivalentModelData(live, previous))
      && !equivalentModelData(comparable(current, true), comparable(next, true), ['modified'])) throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
    if (!equivalentModelData(live, nativeDocumentReviewProtection(next))) setNativeDocumentReviewProtection(next, live)
  }
}

/** Snapshots outside the trusted content history have no evidence of revision capture. */
export function assertDocumentReviewProtectionPublication(current: DocumentModel, next: DocumentModel,
  publication?: DocumentReviewProtectionPublication): void {
  if (publication) { publication(current, next); return }
  if (!equivalentModelData(nativeDocumentReviewProtection(current), nativeDocumentReviewProtection(next))) {
    throw new Error('内容快照不能覆盖当前的原生文档保护设置。')
  }
  if (isDocumentReviewOnly(current) && !equivalentModelData(comparable(current), comparable(next), ['modified'])) {
    throw new Error(DOCUMENT_REVIEW_ONLY_ERROR)
  }
}
