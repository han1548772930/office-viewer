import { shallowRef, watch, type Ref } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { Disposable } from '../../api/events'
import type { DocumentModel, WorkbookModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { EmbedError, EmbedErrorCode, FEmbedHostSurface, embedIdentity, type FUnitRef,
  type OfficeEmbedDescriptor, type OfficeResourceRef } from '../../domain/office-embed'
import { resolveDocumentPermission } from '../document/permissions/document-permissions'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection'
import { historyDefaultWorksheetId } from '../history/office-history-access'
import { sheetClipboardObjectRange } from '../sheet-workbench/sheet-clipboard-object-geometry'
import { resolveOfficeEmbedContext } from './office-embed-host'
import { readOfficeEmbedResource } from './office-embed-model'
import { normalizeOfficeResourceRef, officeResourceRefUnitType } from './office-resource-ref'
import { officeEmbeddedSnapshotModel, officeEmbedStoredAnchor, captureOfficeEmbedModel, type OfficeEmbedSnapshotPurpose, type OfficeEmbedSnapshotCapture } from './office-embed-storage'
import type { OfficeEmbedHostModel } from './office-embed-model'

export interface OfficeLoadUnitOptions {
  unitType?: 1 | 2
  signal?: AbortSignal
  makeCurrent?: boolean
  creationConfig?: Record<string, unknown>
}
export interface OfficeReferencedUnitLoadResult { unitId: string; unitType: 1 | 2 }
export interface OfficeEmbedResourceRefEnsureUnitInput {
  ref: OfficeResourceRef
  unitType: 1 | 2
  createOptions: Omit<OfficeLoadUnitOptions, 'signal' | 'unitType'>
  signal?: AbortSignal
}
export interface OfficeEmbedResourceRefUnitProvider {
  ensureUnit(input: OfficeEmbedResourceRefEnsureUnitInput): OfficeReferencedUnitLoadResult | Promise<OfficeReferencedUnitLoadResult>
}
export interface OfficeEmbedResourceRefProviderMatch {
  fileKinds?: readonly OfficeResourceRef['file']['kind'][]
  uriSchemes?: readonly string[]
  unitTypes?: readonly string[]
  unitSelectors?: readonly string[]
}
export interface OfficeEmbedResourceRefUnitProviderRegistration {
  registrationId: string
  match: OfficeEmbedResourceRefProviderMatch
  priority?: number
  provider: OfficeEmbedResourceRefUnitProvider
}
export interface OfficeLoadedUnit extends OfficeReferencedUnitLoadResult { ref: OfficeResourceRef; providerRegistrationId?: string }
export interface OfficeEmbedRuntimeLease extends Disposable {
  unitId: string
  active: Readonly<Ref<boolean>>
}
interface Registration { value: OfficeEmbedResourceRefUnitProviderRegistration; order: number }
interface Materialization {
  hostUnitId: string
  embedId: string
  localSourceUnitId?: string
  fingerprint: string
  controller: AbortController
  waiters: Set<object>
  result?: OfficeLoadedUnit
  promise: Promise<OfficeLoadedUnit>
  leases: Set<{ active: Ref<boolean>; dispose(): void }>
}
const runtimes = new WeakMap<OfficeStudio, OfficeEmbedRuntime>()

export function officeEmbedRuntimeFor(studio: OfficeStudio): OfficeEmbedRuntime {
  const authority = studio.authority
  let runtime = runtimes.get(authority)
  if (!runtime) { runtime = new OfficeEmbedRuntime(authority); runtimes.set(authority, runtime) }
  return runtime
}
export function captureOfficeEmbedSnapshot<T extends OfficeEmbedHostModel>(studio: OfficeStudio, model: T,
  purpose: OfficeEmbedSnapshotPurpose = 'snapshot', selectedEmbedIds?: ReadonlySet<string>, attachmentSource: 'original' | 'online' = 'online'): OfficeEmbedSnapshotCapture<T> {
  const runtime = officeEmbedRuntimeFor(studio)
  return captureOfficeEmbedModel(studio, model, (hostId, descriptor) => runtime.snapshotChild(hostId, descriptor), purpose, selectedEmbedIds, attachmentSource)
}
export function officeEmbedSourceIdentity(source: OfficeEmbedDescriptor['source']): string {
  return JSON.stringify([normalizeOfficeResourceRef(source.ref), source.unitType, source.creationConfig ?? null], (_key, value: unknown) =>
    value && typeof value === 'object' && !Array.isArray(value) ? Object.fromEntries(Object.entries(value).sort(([a], [b]) => a.localeCompare(b))) : value)
}
function matches(match: OfficeEmbedResourceRefProviderMatch, ref: OfficeResourceRef): boolean {
  if (match.fileKinds && !match.fileKinds.includes(ref.file.kind)
    || match.unitTypes && !match.unitTypes.includes(ref.unit.type)
    || match.unitSelectors && !match.unitSelectors.includes(ref.unit.selector)) return false
  if (match.uriSchemes) {
    if (ref.file.kind !== 'uri') return false
    const scheme = /^([a-z][a-z0-9+.-]*):/i.exec(ref.file.uri)?.[1]?.toLowerCase()
    if (!scheme || !match.uriSchemes.some(value => value.toLowerCase().replace(/:$/, '') === scheme)) return false
  }
  return true
}
function selfRef(unitId: string, unitType: 1 | 2): OfficeResourceRef {
  return { file: { kind: 'self' }, unit: { selector: unitId, type: unitType === 1 ? 'doc' : 'sheet' } }
}

/** One materialization owner per root runtime. Providers supply units to the
 * existing model/history authority; opening a view never creates an engine. */
export class OfficeEmbedRuntime implements Disposable {
  private readonly studio: OfficeStudio
  private readonly providers = new Map<string, Registration>()
  private readonly materializations = new Map<string, Materialization>()
  private readonly childOwners = new Map<string, Materialization>()
  private readonly subscriptions: Disposable[] = []
  private readonly unitLoads = new Map<AbortController, string>()
  private order = 0
  private closed = false
  constructor(studio: OfficeStudio) {
    this.studio = studio
    this.registerUnitProvider({ registrationId: 'local-runtime-resource-ref-unit-provider', priority: -100,
      match: { fileKinds: ['self'], unitTypes: ['doc', 'sheet'] }, provider: { ensureUnit: input => {
        input.signal?.throwIfAborted()
        const model = this.model(input.ref.unit.selector)
        if (!model) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnitNotFound, input.ref)
        const unitType = model.kind === 'document' ? 1 : 2
        if (unitType !== input.unitType) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnitTypeMismatch, input.ref)
        return { unitId: model.id!, unitType }
      } } })
    this.subscriptions.push(
      studio.events.addEvent('ContentChanged', () => this.reconcile()),
      studio.events.addEvent('ContentReadPermissionChanged', () => this.reconcile()),
      studio.events.addEvent('WorkbookDisposed', event => this.releaseUnit(event.workbookId)),
      studio.events.addEvent('DocDisposed', event => this.releaseUnit(event.unitId)),
      studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') this.dispose() }),
      { dispose: studio.editor.history.onSettled(() => this.reconcile(), error => studio.reportObserverError('ContentChanged', error)) },
      { dispose: watch(() => studio.currentUserId, () => this.reconcile(), { flush: 'sync' }) },
    )
  }
  registerUnitProvider(input: OfficeEmbedResourceRefUnitProviderRegistration): Disposable {
    this.assertAlive()
    embedIdentity(input.registrationId, 'registrationId')
    if (this.providers.has(input.registrationId) || !input.provider || typeof input.provider.ensureUnit !== 'function'
      || !input.match || input.priority !== undefined && !Number.isFinite(input.priority)) throw new TypeError('无效或重复的嵌入来源加载器。')
    const value = { ...input, match: cloneModel(input.match) }, registration = { value, order: this.order++ }
    this.providers.set(input.registrationId, registration)
    return { dispose: () => {
      if (this.providers.get(input.registrationId) !== registration) return
      this.providers.delete(input.registrationId)
      for (const [controller, id] of this.unitLoads) if (id === input.registrationId) controller.abort(new Error('嵌入来源加载器已注销。'))
      for (const entry of [...this.materializations.values()]) if (entry.result?.providerRegistrationId === input.registrationId) this.release(entry)
    } }
  }
  listUnitProviders(): OfficeEmbedResourceRefUnitProviderRegistration[] {
    return [...this.providers.values()].map(entry => ({ ...entry.value, match: cloneModel(entry.value.match) }))
  }
  getUnitProvider(ref: OfficeResourceRef): OfficeEmbedResourceRefUnitProviderRegistration | undefined {
    return [...this.providers.values()].filter(entry => matches(entry.value.match, ref))
      .sort((a, b) => (b.value.priority ?? 0) - (a.value.priority ?? 0) || b.order - a.order)[0]?.value
  }
  async loadUnit(refInput: FUnitRef, options: OfficeLoadUnitOptions = {}): Promise<OfficeLoadedUnit> {
    this.assertAlive(); options.signal?.throwIfAborted()
    const ref = normalizeOfficeResourceRef(refInput), unitType = officeResourceRefUnitType(ref)
    if (options.unitType !== undefined && options.unitType !== unitType) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnitTypeMismatch, ref)
    const registration = this.getUnitProvider(ref)
    if (!registration) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, ref)
    const controller = new AbortController(), cancel = () => controller.abort(options.signal?.reason)
    options.signal?.addEventListener('abort', cancel, { once: true }); this.unitLoads.set(controller, registration.registrationId)
    try {
      const request = Promise.resolve().then(() => registration.provider.ensureUnit({ ref: cloneModel(ref), unitType,
        createOptions: { makeCurrent: false, ...(options.creationConfig ? { creationConfig: cloneModel(options.creationConfig) } : {}) }, signal: controller.signal }))
      const result = await abortable(request, controller.signal)
      this.assertAlive(); controller.signal.throwIfAborted()
      if (this.providers.get(registration.registrationId)?.value !== registration) throw new Error('嵌入来源加载器已更换。')
      embedIdentity(result?.unitId, 'unitId')
      const model = this.model(result.unitId)
      if (!model) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnitNotFound, result)
      if (result.unitType !== unitType || (model.kind === 'document' ? 1 : 2) !== unitType) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnitTypeMismatch, result)
      this.assertUnitReadable(model)
      if (options.makeCurrent === true) {
        if (unitType === 1) this.studio.activateDocument(result.unitId)
        else this.studio.activateWorkbook(result.unitId)
      }
      return { ...result, ref: selfRef(result.unitId, unitType), providerRegistrationId: registration.registrationId }
    } finally { this.unitLoads.delete(controller); options.signal?.removeEventListener('abort', cancel) }
  }
  async loadEmbed(hostUnitId: string, embedId: string, options: Omit<OfficeLoadUnitOptions, 'unitType'> = {}): Promise<OfficeLoadedUnit> {
    this.assertAlive(); options.signal?.throwIfAborted()
    const descriptor = this.descriptor(hostUnitId, embedId), key = this.key(hostUnitId, embedId), fingerprint = officeEmbedSourceIdentity(descriptor.source)
    let entry = this.materializations.get(key)
    if (entry && entry.fingerprint !== fingerprint) { this.release(entry); entry = undefined }
    if (!entry) {
      const controller = new AbortController()
      // Only the built-in local provider may restore a parent-owned snapshot.
      // Registered providers retain their own authorization and load contract.
      const ref = normalizeOfficeResourceRef(descriptor.source.ref)
      if (ref.file.kind === 'self' && !this.model(ref.unit.selector)
        && this.getUnitProvider(ref)?.registrationId === 'local-runtime-resource-ref-unit-provider') {
        const host = this.model(hostUnitId), snapshot = host && officeEmbedStoredAnchor(host, descriptor)?.snapshot
        if (snapshot && snapshot.model.id === ref.unit.selector && (snapshot.model.kind === 'document' ? 1 : 2) === descriptor.childType) {
          const child = officeEmbeddedSnapshotModel(snapshot)
          if (child.kind === 'workbook') this.studio.createWorkbook(child, false)
          else this.studio.createDocument(child, false)
        }
      }
      const loading = this.loadUnit(descriptor.source.ref, { signal: controller.signal, unitType: descriptor.childType,
        creationConfig: descriptor.source.creationConfig })
      const created: Materialization = { hostUnitId, embedId, fingerprint, controller,
        ...(ref.file.kind === 'self' ? { localSourceUnitId: ref.unit.selector } : {}), waiters: new Set(), leases: new Set(),
        promise: loading.then(result => {
        controller.signal.throwIfAborted(); this.assertAlive()
        const current = this.descriptor(hostUnitId, embedId)
        if (this.materializations.get(key) !== created || officeEmbedSourceIdentity(current.source) !== fingerprint) throw new Error('嵌入来源已更换。')
        if (result.unitId === hostUnitId || this.isAncestor(result.unitId, hostUnitId)) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'cyclic embed' })
        const owner = this.childOwners.get(result.unitId)
        if (owner && owner !== created) throw new EmbedError(EmbedErrorCode.ChildUnitAlreadyEmbedded, { unitId: result.unitId })
        this.childOwners.set(result.unitId, created); created.result = result
        return result
      }).catch(error => { this.release(created); throw error }) }
      this.materializations.set(key, created)
      entry = created
    }
    const waiter = {}, owned = entry
    owned.waiters.add(waiter)
    try { const result = await abortable(owned.promise, options.signal); this.descriptor(hostUnitId, embedId); return cloneModel(result) }
    finally {
      owned.waiters.delete(waiter)
      if (!owned.result && !owned.waiters.size) this.release(owned)
    }
  }
  resolvedChild(hostUnitId: string, embedId: string): string | undefined {
    if (this.closed) return
    const entry = this.materializations.get(this.key(hostUnitId, embedId))
    if (!entry) return
    try {
      const descriptor = this.descriptor(hostUnitId, embedId)
      if (officeEmbedSourceIdentity(descriptor.source) !== entry.fingerprint) { this.release(entry); return }
      if (entry.result) this.assertUnitReadable(this.model(entry.result.unitId)!)
      return entry.result?.unitId
    } catch { this.release(entry); return }
  }
  snapshotChild(hostUnitId: string, input: OfficeEmbedDescriptor): string | undefined {
    if (!this.model(hostUnitId)) return
    const descriptor = this.descriptor(hostUnitId, input.embedId)
    const loaded = this.resolvedChild(hostUnitId, descriptor.embedId)
    if (loaded) return loaded
    const ref = normalizeOfficeResourceRef(descriptor.source.ref)
    if (ref.file.kind !== 'self' || this.getUnitProvider(ref)?.registrationId !== 'local-runtime-resource-ref-unit-provider') return
    const child = this.model(ref.unit.selector)
    if (!child) return
    if ((child.kind === 'document' ? 1 : 2) !== descriptor.childType) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnitTypeMismatch)
    this.assertUnitReadable(child)
    return child.id
  }
  async acquireView(hostUnitId: string, embedId: string, signal?: AbortSignal): Promise<OfficeEmbedRuntimeLease> {
    const loaded = await this.loadEmbed(hostUnitId, embedId, { signal })
    signal?.throwIfAborted()
    const entry = this.materializations.get(this.key(hostUnitId, embedId))
    if (!entry?.result || entry.result.unitId !== loaded.unitId) throw new Error('嵌入加载结果已失效。')
    const active = shallowRef(true)
    const lease = { unitId: loaded.unitId, active, dispose: () => {
      if (!active.value) return
      active.value = false; entry.leases.delete(lease); signal?.removeEventListener('abort', lease.dispose)
    } }
    entry.leases.add(lease); signal?.addEventListener('abort', lease.dispose, { once: true })
    return lease
  }
  private isAncestor(childId: string, hostId: string): boolean {
    const visited = new Set<string>()
    for (let current = hostId; !visited.has(current);) {
      visited.add(current)
      const owner = this.childOwners.get(current)
      if (!owner) return false
      if (owner.hostUnitId === childId) return true
      current = owner.hostUnitId
    }
    return true
  }
  private descriptor(hostUnitId: string, embedId: string): OfficeEmbedDescriptor {
    this.studio.assertContentReadAllowed(hostUnitId)
    const model = this.model(hostUnitId)
    if (!model) throw new EmbedError(EmbedErrorCode.HostUnitNotFound, { hostUnitId })
    const descriptor = readOfficeEmbedResource(model).embeds[embedId]
    if (!descriptor || descriptor.lifecycle === 'soft-deleted') throw new EmbedError(EmbedErrorCode.DescriptorNotFound, { hostUnitId, embedId })
    const context = resolveOfficeEmbedContext(model, descriptor)
    if (!context.resolved) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { hostUnitId, embedId })
    if (model.kind === 'document' && context.entry === FEmbedHostSurface.DocBlock) {
      if (!resolveDocumentPermission(model.permissionRules ?? [], { documentId: hostUnitId, userId: this.studio.currentUserId }, 'view',
        [{ scope: 'paragraph', id: context.blockId }]).allowed) throw new Error('当前用户无法查看嵌入宿主。')
    } else if (model.kind === 'workbook' && context.entry !== FEmbedHostSurface.DocBlock) {
      const sheet = model.sheets.find(value => value.id === context.subUnitId)
      if (!sheet || !canViewWorksheetProtection(sheet, this.studio.currentUserId)
        || context.entry === FEmbedHostSurface.SheetFloating && !canViewProtectedRanges(sheet,
          [sheetClipboardObjectRange(model, sheet.id, context.bounds)], this.studio.currentUserId)) throw new Error('当前用户无法查看嵌入宿主。')
    }
    return descriptor
  }
  private assertUnitReadable(model: WorkbookModel | DocumentModel): void {
    if (!model) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnitNotFound)
    this.studio.assertContentReadAllowed(model.id!)
    if (model.kind === 'document') {
      if (!resolveDocumentPermission(model.permissionRules ?? [], { documentId: model.id!, userId: this.studio.currentUserId }, 'view').allowed) throw new Error('当前用户无法查看来源文档。')
    } else if (!historyDefaultWorksheetId(model, this.studio.currentUserId)) throw new Error('来源工作簿没有可查看的工作表。')
  }
  private model(unitId: string): WorkbookModel | DocumentModel | undefined { return this.studio.getWorkbookModel(unitId) ?? this.studio.getDocumentModel(unitId) }
  private key(hostUnitId: string, embedId: string): string { return JSON.stringify([hostUnitId, embedId]) }
  private reconcile(): void {
    for (const entry of [...this.materializations.values()]) {
      try {
        const descriptor = this.descriptor(entry.hostUnitId, entry.embedId)
        if (officeEmbedSourceIdentity(descriptor.source) !== entry.fingerprint) { this.release(entry); continue }
        if (entry.result) this.assertUnitReadable(this.model(entry.result.unitId)!)
      } catch { this.release(entry) }
    }
  }
  private releaseUnit(unitId: string): void {
    // Disposal is authoritative before the editor replaces its outgoing model.
    // Revoke readers and pending local loads using the event identity directly.
    for (const entry of [...this.materializations.values()]) {
      if (entry.hostUnitId === unitId || entry.localSourceUnitId === unitId || entry.result?.unitId === unitId) this.release(entry)
    }
    this.reconcile()
  }
  private release(entry: Materialization): void {
    const key = this.key(entry.hostUnitId, entry.embedId)
    if (this.materializations.get(key) === entry) this.materializations.delete(key)
    if (entry.result && this.childOwners.get(entry.result.unitId) === entry) this.childOwners.delete(entry.result.unitId)
    entry.controller.abort()
    for (const lease of [...entry.leases]) lease.dispose()
  }
  private assertAlive(): void { if (this.closed || this.studio.isDisposed) throw new Error('嵌入运行时已关闭。') }
  dispose(): void {
    if (this.closed) return
    this.closed = true
    for (const entry of [...this.materializations.values()]) this.release(entry)
    for (const controller of this.unitLoads.keys()) controller.abort()
    this.unitLoads.clear(); this.providers.clear()
    for (const subscription of this.subscriptions.splice(0)) subscription.dispose()
  }
}
function abortable<T>(promise: Promise<T>, signal?: AbortSignal): Promise<T> {
  if (!signal) return promise
  signal.throwIfAborted()
  return new Promise<T>((resolve, reject) => {
    const cancel = () => reject(signal.reason ?? new DOMException('嵌入加载已取消。', 'AbortError'))
    signal.addEventListener('abort', cancel, { once: true })
    promise.then(resolve, reject).finally(() => signal.removeEventListener('abort', cancel))
  })
}
