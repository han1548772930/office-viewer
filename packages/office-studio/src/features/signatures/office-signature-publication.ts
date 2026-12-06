import type { OfficeStudio } from '../../api/office-studio.ts'
import type { DocumentModel, WorkbookModel } from '../../domain/model.ts'
import { hasOfficeSignatures, normalizeOfficeSignedPackageSource, officeSignatureContentEquivalent } from './office-signature-source.ts'
import type { OfficeSignedPackageSource } from './office-signature-source.ts'
import { OfficeSignatureError } from './office-signature-types.ts'

type Model = WorkbookModel | DocumentModel
export interface OfficeSignatureMutation { readonly signatureMutation: true }
interface MutationPlan {
  unitId: string
  current: Model
  source: OfficeSignedPackageSource | undefined
  label: string
  assertCurrent(): void
  assertAllowed(): void
}
const prepared = new WeakMap<OfficeSignatureMutation, MutationPlan>()
const permits = new WeakMap<OfficeStudio, Set<Model>>()
const restores = new WeakSet<Model>()
/** @internal Issued only after the command checks the real package/model pair. */
export function prepareOfficeSignatureMutation(plan: MutationPlan): OfficeSignatureMutation {
  const token: OfficeSignatureMutation = Object.freeze({ signatureMutation: true })
  prepared.set(token, { ...plan, source: plan.source && normalizeOfficeSignedPackageSource(plan.source) })
  return token
}
/** @internal Consumption prevents replaying the same asynchronous preparation. */
export function takeOfficeSignatureMutation(token: OfficeSignatureMutation): MutationPlan {
  const plan = prepared.get(token)
  if (!plan) throw new OfficeSignatureError('SIGNATURE_INVALID_TRANSACTION', '签名提交缺少有效的来源准备，或已被消费。')
  prepared.delete(token); plan.assertCurrent(); plan.assertAllowed()
  return plan
}
/** Only this exact source-only candidate is admitted. Reentrant commands with
 * another draft/owner still pass through the ordinary signed-content guard. */
export function withOfficeSignaturePublication<T>(studio: OfficeStudio, candidate: Model, publish: () => T): T {
  const allowed = permits.get(studio) ?? new Set<Model>(); permits.set(studio, allowed); allowed.add(candidate)
  try { return publish() } finally { allowed.delete(candidate); if (!allowed.size) permits.delete(studio) }
}
/** An authenticated server snapshot restores its complete author/source pair.
 * Scope remains synchronous and bound to this candidate; unrelated reentrant
 * commands still encounter the ordinary content lock. */
export function withOfficeSignatureRestorePublication<T>(studio: OfficeStudio, candidate: Model, publish: () => T): T {
  restores.add(candidate)
  try { return withOfficeSignaturePublication(studio, candidate, publish) }
  finally { restores.delete(candidate) }
}
export function assertOfficeSignatureContentWrite(studio: OfficeStudio, unitId: string, candidate?: Model): void {
  const current = studio.getWorkbookModel(unitId) ?? studio.getDocumentModel(unitId)
  if (!current) return
  const signed = hasOfficeSignatures(current), nextSigned = candidate && hasOfficeSignatures(candidate)
  if (!signed && !nextSigned) return
  if (candidate && restores.has(candidate) && permits.get(studio)?.has(candidate)) return
  if (candidate && officeSignatureContentEquivalent(current, candidate)) {
    if (JSON.stringify(current.nativeSignature) === JSON.stringify(candidate.nativeSignature) || permits.get(studio)?.has(candidate)) return
  }
  throw new OfficeSignatureError('SIGNATURE_CONTENT_LOCKED', '此文件含有数字签名。请先移除签名，再编辑内容。')
}
/** Unsigned package bytes can remain available for an exact unedited save.
 * Author editing invalidates that cached source; history retains its old copy. */
export function discardChangedUnsignedSignatureSource(current: Model | undefined, candidate: Model): void {
  if (restores.has(candidate)) return
  if (!current || !current.nativeSignature || hasOfficeSignatures(current) || !candidate.nativeSignature) return
  if (!officeSignatureContentEquivalent(current, candidate)) delete candidate.nativeSignature
}
