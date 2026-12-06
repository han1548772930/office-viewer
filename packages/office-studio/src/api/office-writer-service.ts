import { createOfficeWriterClient, OfficeExportError, type ExportOptions, type OfficeWriterClient } from '../services/exportService.ts'
import { isExportWarnings, type ExportOutcome } from '../parser/export-contracts.ts'
import { createWasmTaskControl, isCompleteArrayBufferView, isWasmTaskMetrics, matchesWasmTaskControl, type WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import type { OfficeStudio } from './office-studio.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'

const clients = new WeakMap<OfficeStudio, Set<OfficeWriterClient>>()
const activeBackends = new WeakSet<OfficeWriterClient>()

/** Instance-owned writers retain command permission checks and discard late
 * results after replacement, unload or close, even if an adapter ignores abort. */
export function createStudioWriterClient(studio: OfficeStudio): OfficeWriterClient {
  const registry = officePluginsFor(studio.authority), key = OFFICE_PLATFORM_SERVICES.writer
  const serviceOwner = registry.serviceOwner(key), factory = registry.findService(key) ?? createOfficeWriterClient
  const owned = clients.get(studio) ?? new Set<OfficeWriterClient>()
  clients.set(studio, owned)
  let disposed = false, generation = 0, cancelPending: ((error: Error) => void) | undefined
  const current = () => {
    if (disposed || studio.isDisposed) throw new OfficeExportError('DISPOSED', '写出服务所有者已释放。')
    if (registry.serviceOwner(key) !== serviceOwner) throw new OfficeExportError('EXPORT_STALE_RESULT', '写出服务已替换。')
  }
  const subscription = registry.onServiceChanged(key, () => {
    if (registry.serviceOwner(key) === serviceOwner) return
    cancelPending?.(new OfficeExportError('EXPORT_STALE_RESULT', '写出服务已替换或卸载。'))
    client.dispose()
  })
  const client: OfficeWriterClient = {
    async exportModel(kind, model, options: ExportOptions = {}): Promise<ExportOutcome> {
      current()
      options = { ...options, budget: options.budget && { ...options.budget } }
      const format = options.format ?? (kind === 'workbook' ? 'xlsx' : 'docx')
      if (!model || model.kind !== kind || !['workbook', 'document'].includes(kind)
        || (kind === 'workbook' ? !['xlsx', 'csv', 'tsv', 'pdf'].includes(format) : !['docx', 'pdf'].includes(format)))
        throw new OfficeExportError('EXPORT_INVALID_INPUT', '导出类型或格式与模型不一致。')
      if (options.sheetId !== undefined && (model.kind !== 'workbook' || !model.sheets.some(sheet => sheet.id === options.sheetId)))
        throw new OfficeExportError('EXPORT_INVALID_INPUT', '导出工作表不存在。')
      if (options.oleAttachmentSource !== undefined && !['original', 'online'].includes(options.oleAttachmentSource))
        throw new OfficeExportError('EXPORT_INVALID_INPUT', '嵌入附件导出来源无效。')
      const timeoutMs = options.timeoutMs ?? 120_000
      if (!Number.isFinite(timeoutMs) || timeoutMs <= 0 || timeoutMs > 2_147_483_647) throw new OfficeExportError('EXPORT_INVALID_TIMEOUT', '写出超时时间无效。')
      const requestId = crypto.randomUUID(), unitId = model.id ?? requestId
      const control = createWasmTaskControl('export', requestId, unitId, options.modelRevision ?? 0, options.budget)
      const deadline = performance.now() + timeoutMs, themeRevision = options.chartThemes?.revision.value
      let taskGeneration: number | undefined
      const guard = (context: WasmTaskControl = control) => {
        const live = () => {
          current()
          if (taskGeneration !== undefined && taskGeneration !== generation) throw new OfficeExportError('CANCELLED', '已被新的导出任务替代。')
          if (performance.now() >= deadline) throw new OfficeExportError('EXPORT_TIMEOUT', 'Office 文件导出超时。')
          if (options.signal?.aborted) throw new OfficeExportError('CANCELLED', 'Office 文件导出已取消。')
          if (options.chartThemes?.revision.value !== themeRevision) throw new OfficeExportError('EXPORT_STALE_RESULT', '导出主题已改变。')
        }
        live()
        // The backend owns its request ID. All other control fields must match.
        if (!matchesWasmTaskControl(context, { ...control, requestId: context?.requestId })) throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出服务的任务上下文不一致。')
        if (options.isCurrent?.(context) === false) throw new OfficeExportError('EXPORT_STALE_RESULT', '导出上下文已变化。')
        live()
      }
      guard(); taskGeneration = ++generation
      cancelPending?.(new OfficeExportError('CANCELLED', '已被新的导出任务替代。'))
      guard()
      return new Promise<ExportOutcome>((resolve, reject) => {
        let backend: OfficeWriterClient | undefined, backendOwned = false, settled = false
        const controller = new AbortController()
        const releaseBackend = () => {
          if (!backend || !backendOwned) return
          try { if (typeof backend.dispose === 'function') backend.dispose() }
          finally { activeBackends.delete(backend); backendOwned = false }
        }
        const finish = (error?: unknown, result?: ExportOutcome) => {
          if (settled) return
          settled = true; clearTimeout(timer); options.signal?.removeEventListener('abort', abort)
          if (cancelPending === cancel) cancelPending = undefined
          controller.abort()
          try { releaseBackend() } catch (failure) { if (error === undefined) error = failure }
          if (error === undefined) { try { guard() } catch (failure) { error = failure } }
          if (error !== undefined) reject(error); else resolve(result!)
        }
        const cancel = (error: Error) => finish(error), abort = () => cancel(new OfficeExportError('CANCELLED', 'Office 文件导出已取消。'))
        const timer = setTimeout(() => cancel(new OfficeExportError('EXPORT_TIMEOUT', 'Office 文件导出超时。')), timeoutMs)
        cancelPending = cancel; options.signal?.addEventListener('abort', abort, { once: true })
        Promise.resolve().then(async () => {
          if (settled) return
          guard(); backend = factory()
          if (!backend || typeof backend !== 'object') throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出工厂没有返回可释放的写出器。')
          if (activeBackends.has(backend)) { backend = undefined; throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出工厂不能在并发所有者之间共享同一写出器。') }
          activeBackends.add(backend); backendOwned = true
          if (settled) { releaseBackend(); return }
          if (typeof backend.exportModel !== 'function' || typeof backend.dispose !== 'function') throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出工厂没有返回可释放的写出器。')
          guard()
          const result = await backend.exportModel(kind, model.id ? model : { ...model, id: unitId }, {
            ...options, format, modelRevision: control.baseRevision, budget: { ...control.budget }, signal: controller.signal,
            auxiliaryWorkers: options.auxiliaryWorkers ?? (kind => studio.createAuxiliaryWorker(kind, unitId)),
            computeClientFactory: options.computeClientFactory ?? (() => studio.createComputeClient()),
            timeoutMs: Math.max(1, deadline - performance.now()), isCurrent: context => { guard(context); return !settled },
            onProgress: progress => {
              if (settled) return
              try {
                guard()
                if (!progress || !['loading', 'writing'].includes(progress.stage) || typeof progress.message !== 'string') throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出阶段消息无效。')
                options.onProgress?.(progress); guard()
              } catch (error) { finish(error) }
            },
          })
          if (settled) return
          guard(result?.context)
          if (!result || !(result.bytes instanceof Uint8Array) || !isCompleteArrayBufferView(result.bytes)
            || !result.bytes.byteLength || result.bytes.byteLength > Math.min(control.budget.maxOutputBytes, control.budget.maxWorkingBytes)
            || !matchesWasmTaskControl(result.context, { ...control, requestId: result.context?.requestId })
            || !isExportWarnings(result.warnings) || !isWasmTaskMetrics(result.metrics))
            throw new OfficeExportError('WASM_PROTOCOL_MISMATCH', '写出结果、警告、任务身份或计量不匹配。')
          finish(undefined, result)
        }).catch(error => finish(error))
      })
    },
    dispose() {
      if (disposed) return
      disposed = true; subscription.dispose(); owned.delete(client)
      cancelPending?.(new OfficeExportError('CANCELLED', '写出服务已关闭。'))
    },
  }
  owned.add(client)
  return client
}

export function disposeStudioWriterClients(studio: OfficeStudio): void {
  const owned = clients.get(studio); clients.delete(studio)
  for (const client of [...owned ?? []]) client.dispose()
}
