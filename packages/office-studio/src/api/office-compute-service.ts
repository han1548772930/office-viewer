import { OfficeComputeClient, type ComputeClientOptions } from '../compute/client.ts'
import type { Disposable } from './events'
import type { OfficeStudio } from './office-studio.ts'
import { officePluginsFor } from './office-plugins.ts'
import { OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'

const clients = new WeakMap<OfficeStudio, Set<OfficeComputeClient>>()
const authorityClients = new WeakMap<OfficeStudio, Set<OfficeComputeClient>>()

class StudioComputeClient extends OfficeComputeClient {
  private released = false
  private readonly releaseOwner: () => void
  constructor(options: ComputeClientOptions, releaseOwner: () => void) { super(options)
    this.releaseOwner = releaseOwner
  }
  override dispose(): void {
    if (this.released) return
    this.released = true
    // Unsubscribe first: cancellation/termination callbacks can unload plugins.
    this.releaseOwner()
    super.dispose()
  }
}

/** An independent compute owner for the shared engine or a feature preview.
 * Embedded contexts inherit the authority's service stack, but closing one
 * context releases only its own clients. Protocol/budget/revision checks stay
 * in OfficeComputeClient; a plugin provides the Worker transport only. */
export function createStudioComputeClient(studio: OfficeStudio, options: ComputeClientOptions = {}): OfficeComputeClient {
  if (studio.isDisposed) throw new Error('计算服务所有者已释放。')
  options = { ...options }
  if (options.workerFactory !== undefined && typeof options.workerFactory !== 'function') throw new TypeError('计算 Worker 工厂必须是函数。')
  const authority = studio.authority, registry = officePluginsFor(authority), key = OFFICE_PLATFORM_SERVICES.computeWorker
  const owned = clients.get(studio) ?? new Set<OfficeComputeClient>()
  const shared = authorityClients.get(authority) ?? new Set<OfficeComputeClient>()
  let subscription: Disposable | undefined, owner = registry.serviceOwner(key)
  const client = new StudioComputeClient({ ...options, workerFactory: registry.findService(key) ?? options.workerFactory }, () => {
    subscription?.dispose(); owned.delete(client)
    shared.delete(client)
    if (!owned.size) clients.delete(studio)
    if (!shared.size) authorityClients.delete(authority)
  })
  subscription = registry.onServiceChanged(key, () => {
    const nextOwner = registry.serviceOwner(key)
    if (nextOwner === owner || studio.isDisposed) return
    owner = nextOwner
    client.replaceWorkerFactory(registry.findService(key) ?? options.workerFactory)
  })
  owned.add(client); clients.set(studio, owned)
  shared.add(client); authorityClients.set(authority, shared)
  return client
}

/** Invalidate a closed unit in every independently owned preview/compute
 * client of the same authority. Other units and contexts keep their queues. */
export function forgetStudioComputeDocument(studio: OfficeStudio, documentId: string): void {
  for (const client of [...authorityClients.get(studio.authority) ?? []]) client.forgetDocument(documentId)
}

export function disposeStudioComputeClients(studio: OfficeStudio): void {
  const owned = clients.get(studio); clients.delete(studio)
  for (const client of [...owned ?? []]) client.dispose()
}
