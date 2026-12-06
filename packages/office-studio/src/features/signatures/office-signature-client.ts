import { createWasmTaskControl, isWasmErrorData, isWasmRecord, isWasmTaskMetrics, matchesWasmTaskControl,
  serializeWasmError } from '../../platform/wasm/task-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { isOfficeSignatureVerification, requireTrustedOfficeArchive } from './office-signature-material.ts'
import type { OfficeSignatureArchiveRequest, OfficeSignatureClient, OfficeSignatureCreation, OfficeSignatureOutcome, OfficeSignatureRuntimeOptions } from './office-signature-types.ts'
import { OFFICE_CRL_COUNT_LIMIT, OFFICE_CRL_FILE_LIMIT, OFFICE_OCSP_COUNT_LIMIT, OFFICE_OCSP_RESPONSE_LIMIT, OfficeSignatureError } from './office-signature-types.ts'
import { normalizeOfficeArchiveRequest, officeTimestampAuthorityUrl } from './office-signature-tsa-request.ts'
import { officeOcspResponderUrl } from './office-signature-online-ocsp.ts'
import { OFFICE_EXTERNAL_REFERENCE_BYTE_LIMIT, officeExternalReferenceBytes } from './office-signature-external-references.ts'

interface Pending {
  context: WasmTaskControl
  options: OfficeSignatureRuntimeOptions
  action: 'inspect' | 'sign' | 'remove' | 'archive'
  archivePartName?: string
  started: number
  inputBytes: number
  inputTransfers: number
  resolve(value: OfficeSignatureOutcome): void
  reject(error: unknown): void
  release(): void
}
const failure = (error: unknown) => {
  if (error instanceof OfficeSignatureError) return error
  const data = serializeWasmError(error, { code: 'SIGNATURE_FAILED', message: 'Office 证书签名操作失败。' })
  return new OfficeSignatureError(data.code, data.message, data.details ?? undefined)
}
function copyInput(input: Uint8Array, maximum: number, allowEmpty = false): Uint8Array<ArrayBuffer> {
  if (!(input instanceof Uint8Array) || !(input.buffer instanceof ArrayBuffer) || !allowEmpty && !input.byteLength || input.byteLength > maximum) {
    throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '签名输入缓冲区为空、失效或超过预算。')
  }
  try { return new Uint8Array(input.buffer, input.byteOffset, input.byteLength).slice() }
  catch (error) { throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '签名输入缓冲区已释放。', String(error)) }
}

/** Each owner has one dedicated, reusable I/O Worker. Cancel/timeout/dispose
 * terminate synchronous WASM as well as in-flight WebCrypto, then reject late
 * results by both Worker identity and document request/revision. */
export function createOfficeSignatureClient(createWorker?: (unitId: string) => Worker): OfficeSignatureClient {
  let worker: Worker | undefined, pending: Pending | undefined, disposed = false, generation = 0
  const terminate = () => {
    if (worker) { worker.onmessage = null; worker.onerror = null; worker.onmessageerror = null; worker.terminate() }
    worker = undefined
  }
  const reject = (error: unknown, expected = pending) => {
    if (!expected || pending !== expected) return
    pending = undefined; terminate(); expected.release(); expected.reject(failure(error))
  }
  const current = (task: Pending) => {
    if (disposed || pending !== task || task.options.signal?.aborted) throw new OfficeSignatureError('SIGNATURE_CANCELLED', '签名任务已取消或关闭。')
    if (task.options.isCurrent?.(task.context) === false) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名文档、权限或身份已改变。')
    if (disposed || pending !== task || task.options.signal?.aborted) throw new OfficeSignatureError('SIGNATURE_CANCELLED', '签名任务已取消或关闭。')
  }
  const accept = (value: unknown) => {
    const task = pending
    if (!task) return
    try {
      if (!isWasmRecord(value)) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名 Worker 消息无效。')
      if (value.type === 'protocol-error') throw failure(value.error)
      if (isWasmRecord(value.context) && typeof value.context.requestId === 'string' && value.context.requestId !== task.context.requestId) return
      if (!matchesWasmTaskControl(value.context, task.context)) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名任务的来源或版本不匹配。')
      current(task)
      if (value.type === 'error') {
        if (!isWasmErrorData(value.error)) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名错误结构无效。')
        reject(failure(value.error), task); return
      }
      if (value.type === 'progress') {
        const progress = value.progress
        if (!isWasmRecord(progress) || !['loading', 'references', 'certificates', 'signing', 'verifying', 'writing'].includes(String(progress.stage))
          || typeof progress.message !== 'string' || progress.completed !== undefined && (!Number.isSafeInteger(progress.completed) || Number(progress.completed) < 0)
          || progress.total !== undefined && (!Number.isSafeInteger(progress.total) || Number(progress.total) < 0)
          || progress.completed !== undefined && progress.total !== undefined && Number(progress.completed) > Number(progress.total)) {
          throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名阶段消息无效。')
        }
        task.options.onProgress?.(progress as unknown as Parameters<NonNullable<OfficeSignatureRuntimeOptions['onProgress']>>[0]); current(task); return
      }
      const outcome = value.outcome
      if (value.type !== 'success' || !isWasmRecord(outcome) || !matchesWasmTaskControl(outcome.context, task.context)
        || !Array.isArray(outcome.signatures) || outcome.signatures.length > 32 || !outcome.signatures.every(isOfficeSignatureVerification)
        || typeof outcome.packageSha256 !== 'string' || !/^[0-9a-f]{64}$/.test(outcome.packageSha256) || !isWasmTaskMetrics(outcome.metrics)
        || !isWasmRecord(outcome.materialAssembly) || !Number.isSafeInteger(outcome.materialAssembly.copies) || Number(outcome.materialAssembly.copies) < 0
        || !Number.isSafeInteger(outcome.materialAssembly.bytes) || Number(outcome.materialAssembly.bytes) < 0
        || outcome.metrics.transport.inputBytes !== task.inputBytes || outcome.metrics.transport.inputTransfers !== task.inputTransfers
        || outcome.createdPartName !== undefined && (typeof outcome.createdPartName !== 'string' || !outcome.signatures.some(signature => signature.partName === outcome.createdPartName))) {
        throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名结果、来源或复制计量不匹配。')
      }
      const bytes = outcome.bytes
      if (task.action === 'inspect' ? bytes !== undefined || outcome.metrics.transport.outputTransfers !== 0 || outcome.metrics.transport.outputBytes !== 0
        : !(bytes instanceof Uint8Array) || !(bytes.buffer instanceof ArrayBuffer) || bytes.byteOffset !== 0 || bytes.byteLength !== bytes.buffer.byteLength
          || bytes.byteLength <= 0 || bytes.byteLength > task.context.budget.maxOutputBytes || outcome.metrics.transport.outputTransfers !== 1
          || outcome.metrics.transport.outputBytes !== bytes.byteLength) {
        throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名文件输出缓冲区或长度无效。')
      }
      if (task.action === 'sign' && (typeof outcome.createdPartName !== 'string'
        || !outcome.signatures.some(signature => signature.partName === outcome.createdPartName && signature.integrityValid
          && signature.coverageComplete && signature.cryptographicValid === true))) {
        throw new OfficeSignatureError('SIGNATURE_VERIFICATION_FAILED', '新签名没有通过真实引用和公钥校验。')
      }
      if (task.action === 'archive') {
        if (typeof outcome.archivedPartName !== 'string' || outcome.createdPartName !== undefined) {
          throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '归档结果的签名目标无效。')
        }
        requireTrustedOfficeArchive({ archivedPartName: outcome.archivedPartName, signatures: outcome.signatures }, task.archivePartName!)
      } else if (outcome.archivedPartName !== undefined) {
        throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '归档结果与签名任务不匹配。')
      }
      current(task)
      pending = undefined; task.release()
      task.resolve({ ...outcome, metrics: { ...outcome.metrics, totalMs: performance.now() - task.started } } as unknown as OfficeSignatureOutcome)
    } catch (error) { reject(error, task) }
  }
  const ensureWorker = () => {
    if (worker) return worker
    const instance = createWorker ? createWorker(pending!.context.unitId)
      : new Worker(new URL('./office-signature.worker.ts', import.meta.url), { type: 'module', name: 'office-signature' })
    worker = instance
    instance.onmessage = ({ data }) => { if (worker === instance) accept(data) }
    instance.onerror = event => { if (worker === instance) reject(new OfficeSignatureError('SIGNATURE_WORKER_FAILED', '签名 Worker 异常：' + event.message)) }
    instance.onmessageerror = () => { if (worker === instance) reject(new OfficeSignatureError('SIGNATURE_MESSAGE_FAILED', '签名结果无法传输。')) }
    return instance
  }
  const execute = async (action: Pending['action'], bytes: Uint8Array, creation: OfficeSignatureCreation | undefined,
    partNames: readonly string[] | undefined, raw: OfficeSignatureRuntimeOptions, archive?: OfficeSignatureArchiveRequest): Promise<OfficeSignatureOutcome> => {
    if (disposed) throw new OfficeSignatureError('SIGNATURE_DISPOSED', '签名服务所有者已释放。')
    officeExternalReferenceBytes(raw.externalReferences, 'view')
    const reservation = ++generation
    const options = { ...raw, budget: raw.budget && { ...raw.budget },
      trustedCertificates: raw.trustedCertificates && [...raw.trustedCertificates],
      trustedTimestampCertificates: raw.trustedTimestampCertificates && [...raw.trustedTimestampCertificates],
      revocationIssuerCertificates: raw.revocationIssuerCertificates && [...raw.revocationIssuerCertificates],
      revocationLists: raw.revocationLists && [...raw.revocationLists], ocspResponses: raw.ocspResponses && [...raw.ocspResponses],
      externalReferences: raw.externalReferences?.map(({ uri, bytes }) => ({ uri, bytes })) }
    if (options.signal?.aborted) throw new OfficeSignatureError('SIGNATURE_CANCELLED', '签名任务已取消。')
    const timeout = options.timeoutMs ?? 120000
    if (!Number.isFinite(timeout) || timeout <= 0 || timeout > 2147483647) throw new OfficeSignatureError('SIGNATURE_INVALID_TIMEOUT', '签名超时时间无效。')
    if (options.verificationTime !== undefined && !Number.isFinite(Date.parse(options.verificationTime))) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '证书检查时间无效。')
    const context = createWasmTaskControl('officeSignature', crypto.randomUUID(), options.unitId, options.baseRevision, options.budget)
    const reserved = () => {
      if (disposed || options.signal?.aborted) throw new OfficeSignatureError('SIGNATURE_CANCELLED', '签名任务已取消或关闭。')
      if (generation !== reservation) throw new OfficeSignatureError('SIGNATURE_SUPERSEDED', '签名请求已被重入的新请求替代。')
    }
    const check = () => {
      reserved()
      const valid = options.isCurrent?.(context)
      reserved()
      if (valid === false) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名文档、权限或身份已改变。')
    }
    check()
    if ((options.trustedCertificates?.length ?? 0) > 32 || (options.trustedTimestampCertificates?.length ?? 0) > 32
      || (options.revocationIssuerCertificates?.length ?? 0) > 32
      || partNames && (partNames.length > 32 || !partNames.length || !partNames.every(name => typeof name === 'string' && name.length <= 4096))) {
      throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '证书或待移除签名数量无效。')
    }
    if ((options.revocationLists?.length ?? 0) > OFFICE_CRL_COUNT_LIMIT || (options.ocspResponses?.length ?? 0) > OFFICE_OCSP_COUNT_LIMIT
      || options.requireRevocation !== undefined && typeof options.requireRevocation !== 'boolean') {
      throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '证书吊销检查选项无效。')
    }
    const timestampAuthorityUrl = archive?.timestampAuthorityUrl
      ?? (creation?.timestampAuthorityUrl === undefined ? undefined : officeTimestampAuthorityUrl(creation.timestampAuthorityUrl))
    const ocspResponderUrl = options.ocspResponderUrl === undefined ? undefined : officeOcspResponderUrl(options.ocspResponderUrl)
    if (timestampAuthorityUrl && !options.trustedTimestampCertificates?.length) {
      throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_TRUST', '请求可信时间戳需要提供颁发者信任锚。')
    }
    const started = performance.now(), copied = copyInput(bytes, context.budget.maxInputBytes)
    if (creation && (creation.keyFormat !== undefined && !['pkcs8', 'pkcs12'].includes(creation.keyFormat)
      || creation.keyFormat !== 'pkcs12' && !creation.certificates
      || creation.keyFormat === 'pkcs12' && (!(creation.privateKey instanceof Uint8Array) || creation.certificates !== undefined)
      || creation.pkcs12KeyIndex !== undefined && (creation.keyFormat !== 'pkcs12' || !Number.isSafeInteger(creation.pkcs12KeyIndex) || creation.pkcs12KeyIndex < 0 || creation.pkcs12KeyIndex >= 16))) {
      throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '签名密钥格式、证书或 PFX 密钥序号无效。')
    }
    const certificates = creation?.certificates && copyInput(creation.certificates, 256 * 1024)
    const roots = (options.trustedCertificates ?? []).map(root => copyInput(root, 256 * 1024))
    const timestampRoots = (options.trustedTimestampCertificates ?? []).map(root => copyInput(root, 256 * 1024))
    const revocationIssuers = (options.revocationIssuerCertificates ?? []).map(certificate => copyInput(certificate, 256 * 1024))
    const revocationLists = (options.revocationLists ?? []).map(list => copyInput(list, OFFICE_CRL_FILE_LIMIT))
    const ocspResponses = (options.ocspResponses ?? []).map(response => copyInput(response, OFFICE_OCSP_RESPONSE_LIMIT))
    const externalReferences = (options.externalReferences ?? []).map(({ uri, bytes }) => ({
      uri, bytes: copyInput(bytes, OFFICE_EXTERNAL_REFERENCE_BYTE_LIMIT, true).buffer,
    }))
    let privateKey: CryptoKey | Uint8Array<ArrayBuffer> | undefined
    let password: Uint8Array<ArrayBuffer> | undefined
    try {
      if (creation) {
        if (creation.privateKeyPassword !== undefined) {
          if (!(creation.privateKeyPassword instanceof Uint8Array) || creation.privateKeyPassword.byteLength > 4096) throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '私钥密码超过字节预算。')
          password = creation.privateKeyPassword.slice()
        }
        privateKey = creation.privateKey instanceof Uint8Array ? copyInput(creation.privateKey, creation.keyFormat === 'pkcs12' ? 1024 * 1024 : 256 * 1024) : creation.privateKey
        if (!(privateKey instanceof Uint8Array) && !(typeof CryptoKey !== 'undefined' && privateKey instanceof CryptoKey)) {
          throw new OfficeSignatureError('SIGNATURE_INVALID_INPUT', '签名私钥必须是 PKCS8 字节或真实 CryptoKey。')
        }
      }
      const inputBytes = copied.byteLength + (certificates?.byteLength ?? 0) + roots.reduce((total, root) => total + root.byteLength, 0)
        + timestampRoots.reduce((total, root) => total + root.byteLength, 0)
        + revocationIssuers.reduce((total, certificate) => total + certificate.byteLength, 0)
        + revocationLists.reduce((total, list) => total + list.byteLength, 0)
        + ocspResponses.reduce((total, response) => total + response.byteLength, 0)
        + externalReferences.reduce((total, reference) => total + reference.bytes.byteLength, 0)
        + (privateKey instanceof Uint8Array ? privateKey.byteLength : 0) + (password?.byteLength ?? 0)
      if (inputBytes > context.budget.maxInputBytes || inputBytes * 2 > context.budget.maxWorkingBytes) throw new OfficeSignatureError('SIGNATURE_MEMORY_LIMIT', '签名文件和证书超过内存预算。')
      check()
      reject(new OfficeSignatureError('SIGNATURE_SUPERSEDED', '签名任务已被新的请求替代。'))
      check()
      return await new Promise<OfficeSignatureOutcome>((resolve, rejectPromise) => {
        const buffers = [copied.buffer, ...roots.map(root => root.buffer), ...timestampRoots.map(root => root.buffer),
          ...revocationIssuers.map(certificate => certificate.buffer), ...(certificates ? [certificates.buffer] : []),
          ...(privateKey instanceof Uint8Array ? [privateKey.buffer] : []), ...(password ? [password.buffer] : []),
          ...revocationLists.map(list => list.buffer), ...ocspResponses.map(response => response.buffer),
          ...externalReferences.map(reference => reference.bytes)]
        const abort = () => reject(new OfficeSignatureError('SIGNATURE_CANCELLED', '签名任务已取消。'), task)
        const timer = setTimeout(() => reject(new OfficeSignatureError('SIGNATURE_TIMEOUT', '签名操作超时。'), task), Math.max(1, timeout - (performance.now() - started)))
        const task: Pending = { context, options, action, archivePartName: archive?.partName, started, inputBytes, inputTransfers: buffers.length, resolve, reject: rejectPromise,
          release: () => { clearTimeout(timer); options.signal?.removeEventListener('abort', abort) } }
        pending = task; options.signal?.addEventListener('abort', abort, { once: true })
        try {
          current(task)
          const target = ensureWorker(); current(task)
          target.postMessage({ type: 'office-signature', action, context, bytes: copied.buffer, trustedCertificates: roots.map(root => root.buffer),
            trustedTimestampCertificates: timestampRoots.map(root => root.buffer),
            revocationIssuerCertificates: revocationIssuers.map(certificate => certificate.buffer),
            revocationLists: revocationLists.map(list => list.buffer), ocspResponses: ocspResponses.map(response => response.buffer), requireRevocation: options.requireRevocation,
            ocspResponderUrl, externalReferences,
            verificationTime: options.verificationTime, certificates: certificates?.buffer,
            privateKey: privateKey instanceof Uint8Array ? privateKey.buffer : privateKey, purpose: creation?.purpose, setupId: creation?.setupId,
            privateKeyPassword: password?.buffer,
            keyFormat: creation?.keyFormat, pkcs12KeyIndex: creation?.pkcs12KeyIndex,
            signatureAlgorithm: creation?.signatureAlgorithm, timestampAuthorityUrl, archivePartName: archive?.partName, partNames: partNames && [...partNames],
            moduleUrl: new URL(import.meta.env.BASE_URL + 'wasm-writer/office_writer.js', window.location.href).href }, buffers)
        } catch (error) { reject(error, task) }
      })
    } finally { if (privateKey instanceof Uint8Array && privateKey.byteLength) privateKey.fill(0); if (password?.byteLength) password.fill(0) }
  }
  return { inspect: (bytes, options) => execute('inspect', bytes, undefined, undefined, options),
    sign: (bytes, creation, options) => execute('sign', bytes, creation, undefined, options),
    remove: (bytes, partNames, options) => execute('remove', bytes, undefined, partNames, options),
    archive: async (bytes, request, options) => execute('archive', bytes, undefined, undefined, options, normalizeOfficeArchiveRequest(request)),
    dispose: () => { if (disposed) return; disposed = true; generation++; reject(new OfficeSignatureError('SIGNATURE_CANCELLED', '签名所有者已关闭。')); terminate() } }
}
