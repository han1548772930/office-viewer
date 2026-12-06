import type { OfficeStudio } from './office-studio.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'
import { createOfficeSignatureClient } from '../features/signatures/office-signature-client.ts'
import { createStudioAuxiliaryWorker, defaultAuxiliaryWorkerRequest } from './office-auxiliary-worker-service.ts'
import { isOfficeSignatureVerification, requireTrustedOfficeArchive } from '../features/signatures/office-signature-material.ts'
import { normalizeOfficeArchiveRequest } from '../features/signatures/office-signature-tsa-request.ts'
import type { OfficeSignatureArchiveRequest, OfficeSignatureClient, OfficeSignatureCreation, OfficeSignatureOutcome, OfficeSignatureRuntimeOptions } from '../features/signatures/office-signature-types.ts'
import { OfficeSignatureError } from '../features/signatures/office-signature-types.ts'
import { createWasmTaskControl, isWasmTaskMetrics, matchesWasmTaskControl } from '../platform/wasm/task-protocol.ts'

const clients = new WeakMap<OfficeStudio, Set<{ client: OfficeSignatureClient; unitId?: string }>>()
const activeBackends = new WeakSet<OfficeSignatureClient>()
export function createStudioSignatureClient(studio: OfficeStudio): OfficeSignatureClient {
  const registry = officePluginsFor(studio.authority), key = OFFICE_PLATFORM_SERVICES.signatures
  const owner = registry.serviceOwner(key), factory = registry.findService(key)
    ?? (() => createOfficeSignatureClient(unitId => createStudioAuxiliaryWorker(studio, defaultAuxiliaryWorkerRequest('officeSignature', unitId))))
  let disposed = false, generation = 0, cancelPending: ((error: Error) => void) | undefined
  const entry: { client: OfficeSignatureClient; unitId?: string } = { client: undefined as unknown as OfficeSignatureClient }
  const owned = clients.get(studio) ?? new Set<typeof entry>(); clients.set(studio, owned)
  const current = () => {
    if (disposed || studio.isDisposed) throw new OfficeSignatureError('SIGNATURE_CANCELLED', '签名服务所有者已关闭。')
    if (registry.serviceOwner(key) !== owner) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名服务已替换或卸载。')
  }
  const subscription = registry.onServiceChanged(key, () => {
    if (registry.serviceOwner(key) === owner) return
    cancelPending?.(new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名服务已替换或卸载。'))
    client.dispose()
  })
  const run = async (action: 'inspect' | 'sign' | 'remove' | 'archive', bytes: Uint8Array, creation: OfficeSignatureCreation | undefined,
    partNames: readonly string[] | undefined, raw: OfficeSignatureRuntimeOptions, archive?: OfficeSignatureArchiveRequest): Promise<OfficeSignatureOutcome> => {
    current()
    const options = { ...raw, budget: raw.budget && { ...raw.budget } }
    const archivedPartName = archive?.partName
    if (archivedPartName && !options.trustedTimestampCertificates?.length) {
      throw new OfficeSignatureError('SIGNATURE_TIMESTAMP_TRUST', '归档时间戳需要提供时间戳颁发者信任锚。')
    }
    const reservation = ++generation
    const control = createWasmTaskControl('officeSignature', crypto.randomUUID(), options.unitId, options.baseRevision, options.budget)
    const timeoutMs = options.timeoutMs ?? 120000
    if (!Number.isFinite(timeoutMs) || timeoutMs <= 0 || timeoutMs > 2147483647) throw new OfficeSignatureError('SIGNATURE_INVALID_TIMEOUT', '签名超时时间无效。')
    const deadline = performance.now() + timeoutMs
    const guard = (context = control) => {
      const check = () => {
        current()
        if (generation !== reservation) throw new OfficeSignatureError('SIGNATURE_SUPERSEDED', '签名任务已被新请求替代。')
        if (options.signal?.aborted) throw new OfficeSignatureError('SIGNATURE_CANCELLED', '签名任务已取消。')
        if (performance.now() >= deadline) throw new OfficeSignatureError('SIGNATURE_TIMEOUT', '签名操作超时。')
      }
      check()
      if (!matchesWasmTaskControl(context, { ...control, requestId: context.requestId })) throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名服务的文档或版本不一致。')
      const valid = options.isCurrent?.(context)
      check()
      if (valid === false) throw new OfficeSignatureError('SIGNATURE_STALE_RESULT', '签名文档、身份或权限已改变。')
    }
    guard()
    cancelPending?.(new OfficeSignatureError('SIGNATURE_SUPERSEDED', '签名任务已被新请求替代。'))
    guard(); entry.unitId = options.unitId
    return new Promise<OfficeSignatureOutcome>((resolve, reject) => {
      let backend: OfficeSignatureClient | undefined, ownedBackend = false, settled = false
      const controller = new AbortController()
      const finish = (error?: unknown, outcome?: OfficeSignatureOutcome) => {
        if (settled) return
        settled = true; clearTimeout(timer); options.signal?.removeEventListener('abort', abort)
        if (cancelPending === cancel) cancelPending = undefined
        controller.abort()
        if (backend && ownedBackend) {
          try { backend.dispose() } catch (failure) { error ??= failure }
          finally { activeBackends.delete(backend) }
        }
        if (error === undefined) { try { guard(outcome?.context) } catch (failure) { error = failure } }
        if (error !== undefined) reject(error); else resolve(outcome!)
      }
      const cancel = (error: Error) => finish(error), abort = () => cancel(new OfficeSignatureError('SIGNATURE_CANCELLED', '签名任务已取消。'))
      const timer = setTimeout(() => cancel(new OfficeSignatureError('SIGNATURE_TIMEOUT', '签名操作超时。')), timeoutMs)
      cancelPending = cancel; options.signal?.addEventListener('abort', abort, { once: true })
      Promise.resolve().then(async () => {
        if (settled) return
        guard(); backend = factory()
        if (!backend || typeof backend !== 'object' || activeBackends.has(backend)) {
          backend = undefined; throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名工厂必须返回独立客户端。')
        }
        activeBackends.add(backend); ownedBackend = true
        if (settled) { try { backend.dispose() } finally { activeBackends.delete(backend) }; return }
        if (['inspect', 'sign', 'remove', 'dispose'].some(method => typeof (backend as unknown as Record<string, unknown>)[method] !== 'function')) {
          throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名客户端缺少完整的生命周期接口。')
        }
        guard()
        const runtime = { ...options, signal: controller.signal, timeoutMs: Math.max(1, deadline - performance.now()),
          isCurrent: (context: typeof control) => { guard(context); return !settled },
          onProgress: (progress: Parameters<NonNullable<OfficeSignatureRuntimeOptions['onProgress']>>[0]) => {
            if (settled) return
            try { guard(); options.onProgress?.(progress); guard() } catch (error) { finish(error) }
          } }
        let outcome: OfficeSignatureOutcome
        if (archive) {
          if (typeof backend.archive !== 'function') {
            throw new OfficeSignatureError('SIGNATURE_ARCHIVE_UNSUPPORTED', '当前签名服务未提供归档时间戳。')
          }
          outcome = await backend.archive(bytes, archive, runtime)
        } else {
          outcome = action === 'inspect' ? await backend.inspect(bytes, runtime)
            : action === 'sign' ? await backend.sign(bytes, creation!, runtime) : await backend.remove(bytes, partNames, runtime)
        }
        if (settled) return
        guard(outcome.context)
        if (!Array.isArray(outcome.signatures) || outcome.signatures.length > 32 || !outcome.signatures.every(isOfficeSignatureVerification)
          || !/^[0-9a-f]{64}$/.test(outcome.packageSha256) || !isWasmTaskMetrics(outcome.metrics)
          || !outcome.materialAssembly || !Number.isSafeInteger(outcome.materialAssembly.copies) || outcome.materialAssembly.copies < 0
          || !Number.isSafeInteger(outcome.materialAssembly.bytes) || outcome.materialAssembly.bytes < 0
          || action !== 'inspect' && (!(outcome.bytes instanceof Uint8Array) || !outcome.bytes.byteLength || outcome.bytes.byteLength > control.budget.maxOutputBytes)
          || action === 'sign' && !outcome.signatures.some(signature => signature.partName === outcome.createdPartName
            && signature.integrityValid && signature.coverageComplete && signature.cryptographicValid === true)) {
          throw new OfficeSignatureError('WASM_PROTOCOL_MISMATCH', '签名客户端的结果、原包摘要或公钥检查无效。')
        }
        if (archivedPartName) requireTrustedOfficeArchive(outcome, archivedPartName)
        finish(undefined, outcome)
      }).catch(error => finish(error))
    })
  }
  const client: OfficeSignatureClient = {
    inspect: (bytes, options) => run('inspect', bytes, undefined, undefined, options),
    sign: (bytes, creation, options) => run('sign', bytes, creation, undefined, options),
    remove: (bytes, partNames, options) => run('remove', bytes, undefined, partNames, options),
    archive: async (bytes, request, options) => run('archive', bytes, undefined, undefined, options, normalizeOfficeArchiveRequest(request)),
    dispose() {
      if (disposed) return
      disposed = true; generation++; cancelPending?.(new OfficeSignatureError('SIGNATURE_CANCELLED', '签名服务所有者已关闭。'))
      subscription.dispose(); owned.delete(entry); if (!owned.size) clients.delete(studio)
    },
  }
  entry.client = client; owned.add(entry)
  try { current() } catch (error) { client.dispose(); throw error }
  return client
}
export function disposeStudioSignatureClients(studio: OfficeStudio, unitId?: string): void {
  for (const entry of [...clients.get(studio) ?? []]) if (unitId === undefined || entry.unitId === unitId) entry.client.dispose()
}
