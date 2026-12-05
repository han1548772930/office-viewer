import { createOfficeParserClient, isImportedModel, type OfficeParserClient, type ImportOptions } from '../services/wasmAdapter.ts'
import { ParserError } from '../parser/errors.ts'
import type { ImportedOfficeModel } from '../parser/contracts.ts'
import { createWasmTaskControl, isWasmTaskMetrics, matchesWasmTaskControl, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { OfficeStudio } from './office-studio.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'

const clients = new WeakMap<OfficeStudio, Set<OfficeParserClient>>()
const activeBackends = new WeakSet<OfficeParserClient>()

/** Bind a parser to its instance and current service owner. Replacement/unload
 * immediately cancels pending work, including adapters that ignore signals. */
export function createStudioParserClient(studio: OfficeStudio): OfficeParserClient {
  const registry = officePluginsFor(studio.authority), key = OFFICE_PLATFORM_SERVICES.parser
  const serviceOwner = registry.serviceOwner(key), factory = registry.findService(key) ?? createOfficeParserClient
  const owned = clients.get(studio) ?? new Set<OfficeParserClient>()
  clients.set(studio, owned)
  let disposed = false, generation = 0, cancelPending: ((error: Error) => void) | undefined
  const current = () => {
    if (disposed || studio.isDisposed) throw new ParserError('DISPOSED', '解析服务所有者已释放。')
    if (registry.serviceOwner(key) !== serviceOwner) throw new ParserError('PARSE_STALE_RESULT', '解析服务已替换。')
  }
  const subscription = registry.onServiceChanged(key, () => {
    if (registry.serviceOwner(key) === serviceOwner) return
    cancelPending?.(new ParserError('PARSE_STALE_RESULT', '解析服务已替换或卸载。'))
    client.dispose()
  })
  const client: OfficeParserClient = {
    async parse(file, options: ImportOptions = {}): Promise<ImportedOfficeModel> {
      current()
      options = { ...options, budget: options.budget && { ...options.budget } }
      if (options.signal?.aborted) throw new ParserError('CANCELLED', '已取消解析。')
      const timeoutMs = options.timeoutMs ?? 120_000
      if (!Number.isFinite(timeoutMs) || timeoutMs <= 0 || timeoutMs > 2_147_483_647) throw new ParserError('PARSE_INVALID_TIMEOUT', '解析超时时间无效。')
      if (!file || typeof file.name !== 'string' || typeof file.arrayBuffer !== 'function' || !Number.isSafeInteger(file.size) || file.size <= 0) throw new ParserError('EMPTY_FILE', '文件为空或大小无效。')
      const requestId = crypto.randomUUID(), control = createWasmTaskControl('parse', requestId, options.unitId ?? `import-${requestId}`, options.baseRevision ?? 0, options.budget)
      if (file.size > control.budget.maxInputBytes || file.size > control.budget.maxWorkingBytes) throw new ParserError('WASM_MEMORY_LIMIT', '文件超过解析内存预算。')
      const deadline = performance.now() + timeoutMs
      let taskGeneration: number | undefined
      const guard = (context: WasmTaskControl = control) => {
        current()
        if (taskGeneration !== undefined && taskGeneration !== generation) throw new ParserError('SUPERSEDED', '已被新的解析任务替代。')
        if (performance.now() >= deadline) throw new ParserError('PARSE_TIMEOUT', '解析超时。')
        if (options.signal?.aborted) throw new ParserError('CANCELLED', '已取消解析。')
        if (!matchesWasmTaskControl(context, { ...control, requestId: context?.requestId })) throw new ParserError('WASM_PROTOCOL_MISMATCH', '解析服务的任务上下文不一致。')
        if (options.isCurrent?.(context) === false) throw new ParserError('PARSE_STALE_RESULT', '导入上下文已变化。')
        current()
        if (taskGeneration !== undefined && taskGeneration !== generation) throw new ParserError('SUPERSEDED', '已被新的解析任务替代。')
        if (performance.now() >= deadline) throw new ParserError('PARSE_TIMEOUT', '解析超时。')
        if (options.signal?.aborted) throw new ParserError('CANCELLED', '已取消解析。')
      }
      guard()
      taskGeneration = ++generation
      cancelPending?.(new ParserError('SUPERSEDED', '已被新的解析任务替代。'))
      guard()
      return new Promise<ImportedOfficeModel>((resolve, reject) => {
        let backend: OfficeParserClient | undefined, backendOwned = false, settled = false
        const controller = new AbortController()
        const finish = (error?: unknown, result?: ImportedOfficeModel) => {
          if (settled) return
          settled = true; clearTimeout(timer); options.signal?.removeEventListener('abort', abort)
          if (cancelPending === cancel) cancelPending = undefined
          controller.abort()
          if (backend && backendOwned) {
            try { if (typeof backend.dispose === 'function') backend.dispose() } catch (failure) { if (error === undefined) error = failure }
            finally { activeBackends.delete(backend) }
          }
          if (error === undefined) { try { guard() } catch (failure) { error = failure } }
          if (error !== undefined) reject(error); else resolve(result!)
        }
        const cancel = (error: Error) => finish(error), abort = () => cancel(new ParserError('CANCELLED', '已取消解析。'))
        const timer = setTimeout(() => cancel(new ParserError('PARSE_TIMEOUT', '解析超时。')), timeoutMs)
        cancelPending = cancel; options.signal?.addEventListener('abort', abort, { once: true })
        Promise.resolve().then(async () => {
          if (settled) return
          guard(); backend = factory()
          if (!backend || typeof backend !== 'object') throw new ParserError('WASM_PROTOCOL_MISMATCH', '解析工厂没有返回可释放的解析器。')
          if (activeBackends.has(backend)) { backend = undefined; throw new ParserError('WASM_PROTOCOL_MISMATCH', '解析工厂不能在并发所有者之间共享同一解析器。') }
          activeBackends.add(backend); backendOwned = true
          if (settled) { try { if (typeof backend.dispose === 'function') backend.dispose() } finally { activeBackends.delete(backend) }; return }
          if (typeof backend.parse !== 'function' || typeof backend.dispose !== 'function') throw new ParserError('WASM_PROTOCOL_MISMATCH', '解析工厂没有返回可释放的解析器。')
          guard()
          const result = await backend.parse(file, { ...options, signal: controller.signal, unitId: control.unitId, baseRevision: control.baseRevision,
            budget: { ...control.budget }, isCurrent: context => { guard(context); return !settled },
            onProgress: progress => {
              if (settled) return
              try {
                guard()
                if (!progress || !['loading', 'reading', 'parsing', 'normalizing', 'ready'].includes(progress.stage) || typeof progress.message !== 'string') throw new ParserError('WASM_PROTOCOL_MISMATCH', '解析阶段消息无效。')
                options.onProgress?.(progress); guard()
              } catch (error) { finish(error) }
            } })
          if (settled) return
          guard()
          if (!isImportedModel(result) || result.model.id !== control.unitId || result.fileName !== file.name || result.size !== file.size) {
            throw new ParserError('WASM_PROTOCOL_MISMATCH', '解析服务结果与文件或工作簿身份不一致。')
          }
          if (result.task !== undefined && (!result.task || !matchesWasmTaskControl(result.task.context, { ...control, requestId: result.task.context?.requestId })
            || !isWasmTaskMetrics(result.task.metrics))) throw new ParserError('WASM_PROTOCOL_MISMATCH', '解析服务的任务来源或计量不一致。')
          finish(undefined, result)
        }).catch(error => finish(error))
      })
    },
    dispose() {
      if (disposed) return
      disposed = true; subscription.dispose(); owned.delete(client)
      cancelPending?.(new ParserError('CANCELLED', '解析服务已关闭。'))
    },
  }
  owned.add(client)
  return client
}

export function disposeStudioParserClients(studio: OfficeStudio): void {
  const owned = clients.get(studio); clients.delete(studio)
  for (const client of [...owned ?? []]) client.dispose()
}
