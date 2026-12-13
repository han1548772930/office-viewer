import type { OfficeStudio } from './office-studio.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES, type OfficeAuxiliaryWorkerFactory, type OfficeAuxiliaryWorkerKind, type OfficeAuxiliaryWorkerRequest } from './office-platform-services.ts'
import { WasmProtocolError } from '../platform/wasm/task-protocol.ts'
import type { Disposable } from './events.ts'
import formulaExpressionsUrl from '../compute/formula-expression-source.worker.ts?worker&url'
import smartArtUrl from '../features/sheet-shapes/sheet-smart-art.worker.ts?worker&url'
import pdfWriterUrl from '../parser/pdf.worker.ts?worker&url'
import pdfNativeUrl from '../features/pdf/pdf-native.worker.ts?worker&url'
import documentSearchUrl from '../features/document/compute/document-text-search.worker.ts?worker&url'
import documentMathUrl from '../features/document/latex/latex-math.worker.ts?worker&url'
import documentPaginationUrl from '../features/document/layout/document-pagination.worker.ts?worker&url'
import documentMailMergeQueryUrl from '../features/document/services/document-mail-merge-query.worker.ts?worker&url'
import documentSnapshotUrl from '../parser/document-snapshot.worker.ts?worker&url'
import documentSpellingUrl from '../features/document/spelling/document-spelling.worker.ts?worker&url'
import documentChartDataUrl from '../features/document/charts/document-chart-data.worker.ts?worker&url'
import officeOlePreviewUrl from '../features/attachments/office-ole-preview.worker.ts?worker&url'
import officeSignatureUrl from '../features/signatures/office-signature.worker.ts?worker&url'

interface Owner { studio: OfficeStudio; unitId?: string; stop(message: string): void }
const instances = new WeakMap<OfficeStudio, Set<Owner>>()
// Retired transports cannot be reused either. Weak references do not retain them.
const ownedWorkers = new WeakSet<Worker>()

export function defaultAuxiliaryWorkerRequest(kind: OfficeAuxiliaryWorkerKind, unitId?: string): OfficeAuxiliaryWorkerRequest {
  const urls: Record<OfficeAuxiliaryWorkerKind, string> = {
    formulaExpressions: formulaExpressionsUrl, smartArt: smartArtUrl, pdfWriter: pdfWriterUrl, pdfNative: pdfNativeUrl,
    documentSearch: documentSearchUrl, documentMath: documentMathUrl, documentPagination: documentPaginationUrl,
    documentMailMergeQuery: documentMailMergeQueryUrl, documentSnapshot: documentSnapshotUrl, documentSpelling: documentSpellingUrl,
    documentChartData: documentChartDataUrl, officeSignature: officeSignatureUrl, officeOlePreview: officeOlePreviewUrl,
  }
  if (!Object.hasOwn(urls, kind)) throw new TypeError('功能 Worker 类型无效。')
  return { kind, url: new URL(urls[kind], import.meta.url), options: { type: 'module', name: `office-${kind}` }, unitId }
}

/** Snapshot preparation runs before a Studio exists. Its task owns termination;
 * the same exclusive transport registry prevents sharing it with a live Studio. */
export function createBootstrapAuxiliaryWorker(factory: OfficeAuxiliaryWorkerFactory, request: OfficeAuxiliaryWorkerRequest): Worker {
  const worker = factory({ ...request, url: new URL(request.url.href), options: { ...request.options } })
  if (!worker || typeof worker !== 'object' || ownedWorkers.has(worker))
    throw new WasmProtocolError('WORKER_OWNER_REUSED', '功能 Worker 工厂必须返回独立且未使用的 Worker。')
  ownedWorkers.add(worker)
  let released = false
  const release = () => { if (!released) { released = true; if (typeof worker.terminate === 'function') worker.terminate() } }
  try {
    if (['postMessage', 'terminate', 'addEventListener', 'removeEventListener', 'dispatchEvent'].some(method => typeof Reflect.get(worker, method) !== 'function'))
      throw new WasmProtocolError('WORKER_API_MISSING', '功能 Worker 缺少消息或生命周期接口。')
    const facade = new Proxy(worker, {
      get(target, property) {
        if (property === 'terminate') return release
        if (property === 'postMessage') return (...args: unknown[]) => {
          if (released) throw new WasmProtocolError('WORKER_OWNER_CLOSED', '快照准备 Worker 已释放。')
          return Reflect.apply(target.postMessage, target, args)
        }
        const value = Reflect.get(target, property, target)
        return typeof value === 'function' ? value.bind(target) : value
      },
      set(target, property, value) { return Reflect.set(target, property, value, target) },
    })
    ownedWorkers.add(facade); return facade
  } catch (error) { try { release() } catch { /* Keep the original interface failure. */ } throw error }
}

/** Shared lifetime adapter only: messages, bulk buffers, validation and metrics
 * stay in each feature's existing client. Unload rejects the pending feature
 * task by its normal error path before terminating the independently owned
 * transport. It never replays a retained Worker graph into another engine. */
export function createStudioAuxiliaryWorker(studio: OfficeStudio, request: OfficeAuxiliaryWorkerRequest): Worker {
  if (studio.isDisposed) throw new WasmProtocolError('WORKER_OWNER_CLOSED', '工作台已释放。')
  const registry = officePluginsFor(studio.authority), key = OFFICE_PLATFORM_SERVICES.auxiliaryWorker
  const serviceOwner = registry.serviceOwner(key), factory = registry.findService(key)
  let released = false, stopping = false, subscription: Disposable | undefined
  const authority = studio.authority, unitId = request.unitId
  const owners = instances.get(authority) ?? new Set<Owner>()
  // A host-provided factory may synchronously close or replace its unit.
  // Reserve ownership before calling it, including pre-open snapshot jobs.
  let cancelled = false
  const creating: Owner = { studio, unitId, stop: () => { cancelled = true } }
  owners.add(creating); instances.set(authority, owners)
  let worker: Worker
  try {
    worker = factory ? factory({ ...request, url: new URL(request.url.href), options: { ...request.options } })
      : new Worker(request.url, request.options)
    if (!worker || typeof worker !== 'object' || ownedWorkers.has(worker)) throw new WasmProtocolError('WORKER_OWNER_REUSED', '功能 Worker 工厂必须返回独立且未使用的 Worker。')
    ownedWorkers.add(worker)
  } finally {
    owners.delete(creating)
    if (!owners.size && instances.get(authority) === owners) instances.delete(authority)
  }
  const release = () => {
    if (released) return
    released = true; subscription?.dispose(); owners.delete(owner)
    if (!owners.size && instances.get(authority) === owners) instances.delete(authority)
    try { if (typeof worker.terminate === 'function') worker.terminate() }
    catch (error) { studio.reportObserverError('LifeCycleChanged', error) }
  }
  const owner: Owner = { studio, unitId, stop(message) {
    if (released || stopping) return
    stopping = true
    try {
      const event = typeof ErrorEvent === 'function' ? new ErrorEvent('error', { message }) : new Event('error')
      if (!('message' in event)) Object.defineProperty(event, 'message', { value: message })
      worker.dispatchEvent(event)
    } catch (error) { studio.reportObserverError('LifeCycleChanged', error) }
    finally { release() }
  } }
  const check = () => {
    if (cancelled || released || stopping || studio.isDisposed || registry.serviceOwner(key) !== serviceOwner) {
      owner.stop('功能 Worker 的工作台或服务所有者已改变。')
      throw new WasmProtocolError('WORKER_SERVICE_CHANGED', '功能 Worker 的工作台或服务所有者已改变。')
    }
  }
  try {
    owners.add(owner); instances.set(authority, owners)
    check()
    if (['postMessage', 'terminate', 'addEventListener', 'removeEventListener', 'dispatchEvent'].some(method => typeof Reflect.get(worker, method) !== 'function'))
      throw new WasmProtocolError('WORKER_API_MISSING', '功能 Worker 缺少消息或生命周期接口。')
    check()
    subscription = registry.onServiceChanged(key, () => {
      if (registry.serviceOwner(key) !== serviceOwner) owner.stop('功能 Worker 服务已替换或卸载。')
    })
    check()
    // Native Worker methods require their original receiver. This facade
    // intercepts terminate/postMessage while preserving EventTarget behavior.
    const facade = new Proxy(worker, {
      get(target, property) {
        if (property === 'terminate') return release
        if (property === 'postMessage') return (...args: unknown[]) => { check(); Reflect.apply(target.postMessage, target, args); check() }
        const value = Reflect.get(target, property, target)
        return typeof value === 'function' ? value.bind(target) : value
      },
      set(target, property, value) { return Reflect.set(target, property, value, target) },
    })
    ownedWorkers.add(facade)
    return facade
  } catch (error) { release(); throw error }
}

export function disposeStudioAuxiliaryWorkers(studio: OfficeStudio, unitId?: string): void {
  for (const owner of [...instances.get(studio.authority) ?? []]) {
    if ((studio.authority === studio || owner.studio === studio) && (unitId === undefined || owner.unitId === unitId))
      owner.stop('功能 Worker 所属文档或工作台已关闭。')
  }
}
