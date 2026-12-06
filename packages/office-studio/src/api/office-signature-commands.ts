import type { OfficeStudio } from './office-studio.ts'
import type { DocumentModel, WorkbookModel } from '../domain/model.ts'
import type { OfficeSignatureArchiveRequest, OfficeSignatureCreation, OfficeSignatureOutcome, OfficeSignatureRuntimeOptions } from '../features/signatures/office-signature-types.ts'
import { OFFICE_CRL_COUNT_LIMIT, OFFICE_CRL_FILE_LIMIT, OFFICE_OCSP_COUNT_LIMIT, OFFICE_OCSP_RESPONSE_LIMIT, OfficeSignatureError } from '../features/signatures/office-signature-types.ts'
import { normalizeOfficeSignedPackageSource, officePackageBase64, officePackageSha256, officeSignatureAuthorData, officeSignatureSourcesEqual } from '../features/signatures/office-signature-source.ts'
import { checkedOfficeSignaturePackage, checkedOfficeSignatureOutput } from '../features/signatures/office-signature-package.ts'
import { prepareOfficeSignatureMutation } from '../features/signatures/office-signature-publication.ts'
import { officeSignatureStore } from '../features/signatures/office-signature-store.ts'
import { cloneModel } from '../domain/serialization.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'
import { openOfficeSignaturePanel } from '../features/signatures/office-signature-ui.ts'
import { normalizeOfficeArchiveRequest } from '../features/signatures/office-signature-tsa-request.ts'
import { officeExternalReferenceBytes } from '../features/signatures/office-signature-external-references.ts'

export const OFFICE_SIGNATURE_COMMANDS = Object.freeze({
  inspect: 'office.command.verify-signatures', add: 'office.command.add-signature', remove: 'office.command.remove-signatures',
  archive: 'office.command.archive-signature-timestamp',
  open: 'office.operation.open-signatures',
})
export interface OfficeSignatureCommandInput { unitId: string; expectedRevision?: number; partNames?: readonly string[] }
export type OfficeSignatureCommandOptions = Omit<OfficeSignatureRuntimeOptions, 'unitId' | 'baseRevision'>
export type OfficeSignatureCommandOutcome = Omit<OfficeSignatureOutcome, 'bytes'>
interface Runtime { options: OfficeSignatureCommandOptions; creation?: OfficeSignatureCreation; archive?: OfficeSignatureArchiveRequest }
interface Target {
  unitId: string
  model: WorkbookModel | DocumentModel
  revision: number
  runtime: Runtime
  requestId: string
  assertCurrent(): void
  assertAllowed(): void
  release(): void
}
const runtimeInputs = new WeakMap<object, Runtime>(), prepared = new WeakMap<object, Target>()
const tasks = new WeakMap<OfficeStudio, Map<string, AbortController>>()
const signatureCommands = [OFFICE_SIGNATURE_COMMANDS.inspect, OFFICE_SIGNATURE_COMMANDS.add, OFFICE_SIGNATURE_COMMANDS.remove, OFFICE_SIGNATURE_COMMANDS.archive]
const isSignatureCommand = (id: string) => signatureCommands.some(command => command === id)
/** Private bytes and callbacks are retained out of band before command hooks. */
export function officeSignatureCommandInput(input: OfficeSignatureCommandInput, options: OfficeSignatureCommandOptions = {},
  creation?: OfficeSignatureCreation, archive?: OfficeSignatureArchiveRequest): OfficeSignatureCommandInput {
  const result = { unitId: input.unitId, expectedRevision: input.expectedRevision, partNames: input.partNames && [...input.partNames] }
  let privateKey: OfficeSignatureCreation['privateKey'] | undefined
  let password: Uint8Array | undefined
  try {
    officeExternalReferenceBytes(options.externalReferences, 'view')
    if (options.revocationLists && (options.revocationLists.length > OFFICE_CRL_COUNT_LIMIT
      || options.revocationLists.some(list => !(list instanceof Uint8Array) || !list.byteLength || list.byteLength > OFFICE_CRL_FILE_LIMIT))) {
      throw new OfficeSignatureError('SIGNATURE_CRL_BUDGET', '证书吊销列表的大小或数量无效。')
    }
    if (options.ocspResponses && (options.ocspResponses.length > OFFICE_OCSP_COUNT_LIMIT
      || options.ocspResponses.some(response => !(response instanceof Uint8Array) || !response.byteLength || response.byteLength > OFFICE_OCSP_RESPONSE_LIMIT))) {
      throw new OfficeSignatureError('SIGNATURE_OCSP_BUDGET', 'OCSP 回执的大小或数量无效。')
    }
    privateKey = creation?.privateKey instanceof Uint8Array ? creation.privateKey.slice() : creation?.privateKey
    password = creation?.privateKeyPassword?.slice()
    const secret = creation && { ...creation, certificates: creation.certificates?.slice(), privateKey: privateKey!, privateKeyPassword: password }
    runtimeInputs.set(result, { creation: secret, archive: archive && normalizeOfficeArchiveRequest(archive),
      options: { ...options, budget: options.budget && { ...options.budget },
      trustedCertificates: options.trustedCertificates?.map(certificate => certificate.slice()),
      trustedTimestampCertificates: options.trustedTimestampCertificates?.map(certificate => certificate.slice()),
      revocationIssuerCertificates: options.revocationIssuerCertificates?.map(certificate => certificate.slice()),
      revocationLists: options.revocationLists?.map(list => list.slice()),
      ocspResponses: options.ocspResponses?.map(response => response.slice()),
      externalReferences: options.externalReferences?.map(({ uri, bytes }) => ({ uri, bytes: bytes.slice() })) } })
    return result
  } catch (error) { if (privateKey instanceof Uint8Array) privateKey.fill(0); password?.fill(0); throw error }
}
/** Cleanup also covers a closed Studio, capture failure or cancelled command
 * hook, before a task/Worker has been created. Caller-owned keys are untouched. */
export function releaseOfficeSignatureCommandInput(raw: unknown): void {
  if (!raw || typeof raw !== 'object' || prepared.has(raw)) return
  const runtime = runtimeInputs.get(raw)
  runtimeInputs.delete(raw)
  if (runtime?.creation?.privateKey instanceof Uint8Array) runtime.creation.privateKey.fill(0)
  runtime?.creation?.privateKeyPassword?.fill(0)
}
export function officeSignatureCommandData(raw: unknown): unknown {
  if (!raw || typeof raw !== 'object') return raw
  const input = raw as OfficeSignatureCommandInput
  return { unitId: input.unitId, expectedRevision: input.expectedRevision, partNames: input.partNames && [...input.partNames] }
}
export function isOfficeSignatureCommand(id: string): boolean { return isSignatureCommand(id) }
export function captureOfficeSignatureCommandTarget(studio: OfficeStudio, id: string, raw: unknown): Target | undefined {
  if (!isSignatureCommand(id)) return undefined
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '签名命令缺少文档目标。')
  const input = raw as OfficeSignatureCommandInput
  if (typeof input.unitId !== 'string' || !input.unitId || Object.keys(input).some(key => !['unitId', 'expectedRevision', 'partNames'].includes(key))) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '签名命令参数必须使用公开 DTO，私钥通过签名 API 的运行参数传入。')
  }
  if (prepared.has(input)) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '同一签名参数对象已有待执行的任务。')
  const model = studio.getWorkbookModel(input.unitId) ?? studio.getDocumentModel(input.unitId)
  if (!model) throw new OfficeSignatureError('SIGNATURE_UNIT_MISSING', '签名文档已关闭。')
  const runtime = runtimeInputs.get(input) ?? { options: {} }
  if (id === OFFICE_SIGNATURE_COMMANDS.add && !runtime.creation) throw new OfficeSignatureError('SIGNATURE_PRIVATE_KEY_MISSING', '添加签名需要通过签名 API 提供证书和私钥。')
  const revision = model.kind === 'workbook' ? studio.getWorkbookRevision(input.unitId) : studio.getDocumentRevision(input.unitId)
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名目标版本已改变。')
  if (input.partNames !== undefined && (!Array.isArray(input.partNames) || !input.partNames.length || input.partNames.length > 32
    || input.partNames.some(name => typeof name !== 'string' || name.length > 4096))) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '待移除的签名列表无效。')
  if (id === OFFICE_SIGNATURE_COMMANDS.archive) {
    if (!runtime.archive || input.partNames?.length !== 1 || runtime.archive.partName !== input.partNames[0]) {
      throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '归档命令需要通过签名 API 指定一个签名和时间戳服务地址。')
    }
    if (!model.nativeSignature?.partNames.includes(runtime.archive.partName) || model.nativeSignature.graphErrors.length) {
      throw new OfficeSignatureError('SIGNATURE_ARCHIVE_PREREQUISITE', '当前文件缺少所选签名，或签名关系已损坏。')
    }
    if (!runtime.options.trustedTimestampCertificates?.length) {
      throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_TRUST', '归档时间戳需要提供时间戳颁发者信任锚。')
    }
  }
  const user = studio.currentUserId, history = studio.editor.history.units[input.unitId], savepoint = studio.editor.history.captureSavepoint(input.unitId)
  const author = officeSignatureAuthorData(model), source = model.nativeSignature && normalizeOfficeSignedPackageSource(model.nativeSignature), data = JSON.stringify(officeSignatureCommandData(input))
  const registry = officePluginsFor(studio.authority), signatureService = registry.serviceOwner(OFFICE_PLATFORM_SERVICES.signatures), requestId = crypto.randomUUID()
  const parserService = registry.serviceOwner(OFFICE_PLATFORM_SERVICES.parser), writerService = registry.serviceOwner(OFFICE_PLATFORM_SERVICES.writer)
  const assertAllowed = () => id === OFFICE_SIGNATURE_COMMANDS.inspect ? studio.assertNativeSignatureReadAllowed(input.unitId)
    : studio.assertNativeSignatureWriteAllowed(input.unitId,
      id === OFFICE_SIGNATURE_COMMANDS.add ? 'add' : id === OFFICE_SIGNATURE_COMMANDS.archive ? 'archive' : 'remove')
  const assertState = () => {
    const live = model.kind === 'workbook' ? studio.getWorkbookModel(input.unitId) : studio.getDocumentModel(input.unitId)
    const latest = live && (live.kind === 'workbook' ? studio.getWorkbookRevision(input.unitId) : studio.getDocumentRevision(input.unitId))
    const point = studio.editor.history.captureSavepoint(input.unitId)
    if (studio.isDisposed || runtime.options.signal?.aborted || live !== model || latest !== revision || studio.currentUserId !== user
      || studio.editor.history.units[input.unitId] !== history || point.generation !== savepoint.generation || point.revision !== savepoint.revision
      || registry.serviceOwner(OFFICE_PLATFORM_SERVICES.signatures) !== signatureService || JSON.stringify(officeSignatureCommandData(input)) !== data
      || registry.serviceOwner(OFFICE_PLATFORM_SERVICES.parser) !== parserService || registry.serviceOwner(OFFICE_PLATFORM_SERVICES.writer) !== writerService
      || runtimeInputs.get(input) !== undefined && runtimeInputs.get(input) !== runtime || !officeSignatureSourcesEqual(model.nativeSignature, source) || officeSignatureAuthorData(model) !== author) {
      throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名文档、历史、权限、服务或身份已改变。')
    }
  }
  const assertCurrent = () => { assertState(); assertAllowed(); assertState() }
  const target: Target = { unitId: input.unitId, model, revision, runtime, requestId, assertCurrent, assertAllowed,
    release() {
      if (prepared.get(input) === target) prepared.delete(input)
      if (runtimeInputs.get(input) === runtime) runtimeInputs.delete(input)
      if (runtime.creation?.privateKey instanceof Uint8Array) runtime.creation.privateKey.fill(0)
      runtime.creation?.privateKeyPassword?.fill(0)
    } }
  assertCurrent(); prepared.set(input, target)
  return target
}
export function registerOfficeSignatureCommands(studio: OfficeStudio): { dispose(): void } {
  const registrations = signatureCommands.map(id =>
    studio.registerCommand<OfficeSignatureCommandInput, OfficeSignatureCommandOutcome>(id, async input => {
      if (!prepared.has(input)) captureOfficeSignatureCommandTarget(studio, id, input)
      const target = prepared.get(input)!, store = officeSignatureStore(studio.pinia)
      const owners = tasks.get(studio) ?? new Map<string, AbortController>(); tasks.set(studio, owners)
      const controller = new AbortController(), abort = () => controller.abort()
      const previous = owners.get(input.unitId); owners.set(input.unitId, controller); previous?.abort()
      target.runtime.options.signal?.addEventListener('abort', abort, { once: true })
      let client: ReturnType<OfficeStudio['createSignatureClient']> | undefined
      const check = () => {
        controller.signal.throwIfAborted()
        if (owners.get(input.unitId) !== controller) throw new OfficeSignatureError('SIGNATURE_SUPERSEDED', '签名操作已被新的请求替代。')
        target.assertCurrent()
        if (owners.get(input.unitId) !== controller) throw new OfficeSignatureError('SIGNATURE_SUPERSEDED', '签名操作已被重入的新请求替代。')
      }
      const options = { ...target.runtime.options, signal: controller.signal, unitId: input.unitId, baseRevision: target.revision,
        isCurrent: (context: Parameters<NonNullable<OfficeSignatureRuntimeOptions['isCurrent']>>[0]) => {
          check(); const valid = target.runtime.options.isCurrent?.(context); check(); return valid !== false
        }, onProgress: (progress: Parameters<NonNullable<OfficeSignatureRuntimeOptions['onProgress']>>[0]) => {
          check()
          if (store.units[input.unitId]?.requestId === target.requestId) store.units[input.unitId]!.progress = progress
          target.runtime.options.onProgress?.(progress); check()
        } }
      try {
        check(); client = studio.createSignatureClient(); check()
        store.units[input.unitId] = { requestId: target.requestId, busy: true, revision: target.revision, packageSha256: target.model.nativeSignature?.packageSha256, signatures: [] }
        let bytes: Uint8Array<ArrayBuffer>
        if (target.model.nativeSignature) bytes = await checkedOfficeSignaturePackage(studio, target.model, options, check)
        else {
          const writer = studio.createWriterClient()
          try { bytes = (await writer.exportModel(target.model.kind, target.model, { ...options, format: target.model.kind === 'workbook' ? 'xlsx' : 'docx', userId: studio.currentUserId })).bytes as Uint8Array<ArrayBuffer> }
          finally { writer.dispose() }
          check()
          if (id === OFFICE_SIGNATURE_COMMANDS.add) {
            const source = normalizeOfficeSignedPackageSource({ version: 1, format: target.model.kind === 'workbook' ? 'xlsx' : 'docx',
              packageBase64: officePackageBase64(bytes), packageSha256: await officePackageSha256(bytes), partNames: [], graphErrors: [] })
            const copy = { ...target.model, nativeSignature: source }
            bytes = await checkedOfficeSignaturePackage(studio, copy, options, check)
          }
        }
        check()
        let outcome: OfficeSignatureOutcome
        if (id === OFFICE_SIGNATURE_COMMANDS.archive) {
          if (!client.archive) throw new OfficeSignatureError('SIGNATURE_ARCHIVE_UNSUPPORTED', '当前签名服务未提供归档时间戳。')
          outcome = await client.archive(bytes, target.runtime.archive!, options)
        } else {
          outcome = id === OFFICE_SIGNATURE_COMMANDS.inspect ? await client.inspect(bytes, options)
            : id === OFFICE_SIGNATURE_COMMANDS.add ? await client.sign(bytes, target.runtime.creation!, options) : await client.remove(bytes, input.partNames, options)
        }
        check()
        if (id !== OFFICE_SIGNATURE_COMMANDS.inspect && (id === OFFICE_SIGNATURE_COMMANDS.add || target.model.nativeSignature)) {
          if (!outcome.bytes) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名操作没有返回真实 Office 文件。')
          const source = await checkedOfficeSignatureOutput(studio, target.model, outcome.bytes, outcome.packageSha256,
            outcome.signatures.map(signature => signature.partName), options, check)
          check()
          if (id === OFFICE_SIGNATURE_COMMANDS.archive) {
            const original = target.model.nativeSignature!
            if (source.packageSha256 === original.packageSha256 || source.graphErrors.length
              || source.partNames.length !== original.partNames.length || source.partNames.some(part => !original.partNames.includes(part))) {
              throw new OfficeSignatureError('SIGNATURE_VERIFICATION_FAILED', '归档结果缺少文件更新，或改变了原有签名列表。')
            }
          }
          const mutation = prepareOfficeSignatureMutation({ unitId: input.unitId, current: target.model, source,
            label: id === OFFICE_SIGNATURE_COMMANDS.add ? '添加证书数字签名'
              : id === OFFICE_SIGNATURE_COMMANDS.archive ? '添加归档时间戳' : '移除证书数字签名',
            assertCurrent: check, assertAllowed: target.assertAllowed })
          studio.commitOfficeSignatureSource(mutation)
        }
        const revision = target.model.kind === 'workbook' ? studio.getWorkbookRevision(input.unitId) : studio.getDocumentRevision(input.unitId)
        if (store.units[input.unitId]?.requestId === target.requestId) store.units[input.unitId] = { busy: false, revision, packageSha256: outcome.packageSha256, signatures: cloneModel(outcome.signatures) }
        const { bytes: _bytes, ...publicOutcome } = outcome
        return publicOutcome
      } catch (error) {
        if (store.units[input.unitId]?.requestId === target.requestId) store.units[input.unitId] = { busy: false, revision: target.revision, signatures: [],
          error: { code: error instanceof OfficeSignatureError ? error.code : 'SIGNATURE_FAILED', message: error instanceof Error ? error.message : String(error) } }
        throw error
      } finally {
        client?.dispose(); controller.abort(); target.runtime.options.signal?.removeEventListener('abort', abort)
        if (owners.get(input.unitId) === controller) owners.delete(input.unitId)
        if (!owners.size) tasks.delete(studio)
        target.release()
      }
    }, { asynchronous: true }))
  registrations.push(studio.registerCommand<{ unitId?: string } | undefined, boolean>(OFFICE_SIGNATURE_COMMANDS.open, input => {
    const unitId = input?.unitId ?? (studio.editor.state.activeKind === 'workbook' ? studio.activeWorkbookId : studio.activeDocumentId)
    return openOfficeSignaturePanel(studio, unitId)
  }))
  return { dispose() { for (const registration of registrations) registration.dispose(); disposeOfficeSignatureTasks(studio) } }
}
export function disposeOfficeSignatureTasks(studio: OfficeStudio, unitId?: string): void {
  const owned = tasks.get(studio)
  for (const [id, controller] of owned ?? []) if (unitId === undefined || id === unitId) { controller.abort(); owned?.delete(id) }
  if (!owned?.size) tasks.delete(studio)
  officeSignatureStore(studio.pinia).clear(unitId)
}
