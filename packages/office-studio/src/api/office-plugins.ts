import { shallowReactive, type Component } from 'vue'
import { assertOfficeDataSourceService } from './office-data-source-services.ts'
import { assertOfficePlatformService, OFFICE_PLATFORM_SERVICES } from './office-platform-services.ts'
import type { Disposable } from './events'
import type { OfficeStudio, OfficeCommandHandler } from './office-studio'
import { workbenchMenuRegistryFor, type WorkbenchUiPart } from '../platform/ribbon/workbench-menu-registry'
import type { OfficeShortcut } from '../platform/ribbon/workbench-shortcuts'
import type { OfficeUIPartOptions, OfficeOverlayOptions, OfficeMessageOptions } from '../platform/ribbon/workbench-ui-extensions'
import type { OfficeFontCatalogInput } from '../platform/ribbon/workbench-font-catalog'
import { FMenu, FSubmenu, type IFacadeMenuItem, type IFacadeSubmenuItem } from './menu-facade'

export type OfficeServiceKey<T = unknown> = (string | symbol) & { readonly __serviceType?: T }
export interface OfficePluginContext {
  readonly studio: OfficeStudio
  readonly signal: AbortSignal
  readonly config: Readonly<Record<string, unknown>>
  own<T extends Disposable>(resource: T): T
  service<T>(key: OfficeServiceKey<T>): T
  provide<T>(key: OfficeServiceKey<T>, value: T): Disposable
  registerCommand<P, R>(id: string, handler: OfficeCommandHandler<P, R | Promise<R>>, options?: { asynchronous?: boolean }): Disposable
  registerComponent(name: string, component: Component): Disposable
  registerUIPart(part: WorkbenchUiPart, component: string | Component, options?: OfficeUIPartOptions): Disposable
  registerShortcut(shortcut: OfficeShortcut): Disposable
  addFonts(fonts: readonly OfficeFontCatalogInput[]): Disposable
  createMenu(item: IFacadeMenuItem): FMenu
  createSubmenu(item: IFacadeSubmenuItem): FSubmenu
  openDialog(options: OfficeOverlayOptions): Disposable
  openSidebar(options: OfficeOverlayOptions): Disposable
  showMessage(options: string | OfficeMessageOptions): Disposable
}
export interface OfficePlugin {
  id: string
  dependencies?: readonly string[]
  defaults?: Record<string, unknown>
  validateConfig?: (config: Readonly<Record<string, unknown>>) => void
  install(context: OfficePluginContext): void | Disposable | Promise<void | Disposable>
}
interface Installed {
  plugin: OfficePlugin
  controller: AbortController
  resources: Disposable[]
  status: 'installing' | 'ready'
  dependencies: readonly string[]
}
interface Service { owner: symbol; value: unknown }

function configCopy(value: unknown): Record<string, unknown> {
  if (value === undefined) return {}
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))) throw new TypeError('插件配置必须是普通对象。')
  // Config is data. Reject functions/accessors, cycles and exotic prototypes;
  // preserving a separate copy prevents plugins from rewriting host options.
  const seen = new Set<object>()
  let size = 0
  const charge = (length: number) => { size += length; if (size > 1024 * 1024) throw new RangeError('插件配置超过 1 MiB。') }
  const copy = (item: unknown, depth: number): unknown => {
    if (depth > 64) throw new TypeError('插件配置嵌套过深。')
    if (typeof item === 'string') { if (item.length > 1024 * 1024) throw new RangeError('插件配置超过 1 MiB。'); charge(JSON.stringify(item).length); return item }
    if (item === null || typeof item === 'boolean' || typeof item === 'number' && Number.isFinite(item)) { charge(String(item).length); return item }
    if (!item || typeof item !== 'object' || seen.has(item) || Object.getOwnPropertySymbols(item).length
      || !Array.isArray(item) && ![Object.prototype, null].includes(Object.getPrototypeOf(item))) throw new TypeError('插件配置必须是无循环的可序列化数据。')
    seen.add(item)
    charge(2)
    if (Array.isArray(item) && item.length > 1024 * 1024) throw new RangeError('插件配置超过 1 MiB。')
    const result: Record<string, unknown> | unknown[] = Array.isArray(item) ? [] : Object.create(null)
    let arrayIndex = 0
    for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(item))) {
      if (Array.isArray(item) && key === 'length') continue
      if (Array.isArray(item) && key !== String(arrayIndex++)) throw new TypeError('插件配置数组必须连续且不能包含额外属性。')
      if (!descriptor.enumerable || !('value' in descriptor)) throw new TypeError('插件配置不允许访问器。')
      charge(Array.isArray(item) ? 1 : JSON.stringify(key).length + 2)
      Object.defineProperty(result, key, { value: copy(descriptor.value, depth + 1), enumerable: true, configurable: true, writable: true })
    }
    if (Array.isArray(item) && arrayIndex !== item.length) throw new TypeError('插件配置数组不能包含空位。')
    seen.delete(item); return Object.freeze(result)
  }
  return copy(value, 0) as Record<string, unknown>
}

/** Instance plugin ownership: install rollback, dependency-safe unload and
 * stacked service replacement. No plugin config is treated as authorization. */
export class OfficePluginRegistry {
  readonly errors: unknown[] = []
  private readonly plugins = new Map<string, Installed>()
  private readonly services = shallowReactive(new Map<OfficeServiceKey, readonly Service[]>())
  private readonly inherited = shallowReactive(new Map<OfficeServiceKey, Service>())
  private readonly transportLinks: Disposable[] = []
  private readonly serviceObservers = new Map<OfficeServiceKey, Set<() => void>>()
  private disposed = false
  private readonly studio: OfficeStudio
  constructor(studio: OfficeStudio) {
    this.studio = studio
  }
  private alive(): void { if (this.disposed || this.studio.isDisposed) throw new Error('插件实例已释放。') }
  private effectiveService(key: OfficeServiceKey): Service | undefined {
    return this.services.get(key)?.at(-1) ?? this.inherited.get(key)
  }
  /** Only raw transport factories cross independent document boundaries. A
   * child's own stack wins even when a parent plugin is replaced or unloaded. */
  inheritTransports(parent: OfficePluginRegistry): void {
    this.alive(); parent.alive()
    if (this === parent || this.transportLinks.length) throw new Error('嵌入工作台的传输服务已绑定。')
    for (const key of [OFFICE_PLATFORM_SERVICES.parser, OFFICE_PLATFORM_SERVICES.writer,
      OFFICE_PLATFORM_SERVICES.computeWorker, OFFICE_PLATFORM_SERVICES.auxiliaryWorker]) {
      const sync = () => {
        if (this.disposed || this.studio.isDisposed) return
        const previous = this.serviceOwner(key)
        const entry = parent.disposed || parent.studio.isDisposed ? undefined : parent.effectiveService(key)
        if (entry) this.inherited.set(key, entry)
        else this.inherited.delete(key)
        if (previous !== this.serviceOwner(key)) this.notifyService(key)
      }
      this.transportLinks.push(parent.onServiceChanged(key, sync))
      sync()
    }
  }
  findService<T>(key: OfficeServiceKey<T>): T | undefined {
    this.alive(); return this.effectiveService(key)?.value as T | undefined
  }
  getService<T>(key: OfficeServiceKey<T>): T {
    this.alive(); const entry = this.effectiveService(key)
    if (!entry) throw new Error(`服务未注册：${String(key)}`)
    return entry.value as T
  }
  /** Identity changes even if two plugin owners supply the same factory. */
  serviceOwner(key: OfficeServiceKey): symbol | undefined { return this.effectiveService(key)?.owner }
  onServiceChanged(key: OfficeServiceKey, listener: () => void): Disposable {
    this.alive()
    const listeners = this.serviceObservers.get(key) ?? new Set<() => void>()
    listeners.add(listener); this.serviceObservers.set(key, listeners)
    return { dispose: () => { listeners.delete(listener); if (!listeners.size) this.serviceObservers.delete(key) } }
  }
  private notifyService(key: OfficeServiceKey): void {
    for (const listener of [...this.serviceObservers.get(key) ?? []]) {
      try { listener() } catch (error) { this.errors.push(error) }
    }
  }
  provideService<T>(key: OfficeServiceKey<T>, value: T): Disposable {
    this.alive(); if (typeof key !== 'string' && typeof key !== 'symbol' || key === '') throw new TypeError('服务标识无效。')
    assertOfficeDataSourceService(key, value)
    assertOfficePlatformService(key, value)
    const entry = { owner: Symbol('service'), value }, stack = this.services.get(key) ?? []
    this.services.set(key, [...stack, entry])
    this.notifyService(key)
    return { dispose: () => {
      const current = this.services.get(key)
      if (!current?.includes(entry)) return
      const remaining = current.filter(item => item !== entry)
      if (remaining.length) this.services.set(key, remaining)
      else this.services.delete(key)
      if (current.at(-1) === entry) this.notifyService(key)
    } }
  }
  async install(plugin: OfficePlugin, options: Record<string, unknown> = {}): Promise<Disposable> {
    this.alive()
    if (!plugin || typeof plugin.id !== 'string' || !plugin.id.trim() || typeof plugin.install !== 'function') throw new TypeError('插件标识或安装函数无效。')
    plugin = { ...plugin }
    if (this.plugins.has(plugin.id)) throw new Error(`插件已安装或正在安装：${plugin.id}`)
    const dependencies = [...plugin.dependencies ?? []]
    if (dependencies.some(id => typeof id !== 'string' || id === plugin.id || this.plugins.get(id)?.status !== 'ready')) throw new Error('插件依赖未安装、正在安装或存在循环。')
    const config = Object.freeze({ ...configCopy(plugin.defaults), ...configCopy(options) })
    plugin.validateConfig?.(config); this.alive()
    if (this.plugins.has(plugin.id)) throw new Error(`插件注册发生重入：${plugin.id}`)
    if (dependencies.some(id => this.plugins.get(id)?.status !== 'ready')) throw new Error('插件依赖在配置校验期间已卸载。')
    const state: Installed = { plugin, dependencies, controller: new AbortController(), resources: [], status: 'installing' }
    this.plugins.set(plugin.id, state)
    const current = () => { this.alive(); state.controller.signal.throwIfAborted(); if (this.plugins.get(plugin.id) !== state) throw new Error('插件安装已取消。') }
    const own = <T extends Disposable>(resource: T): T => {
      if (!resource || typeof resource.dispose !== 'function') throw new TypeError('插件资源必须可以释放。')
      try { current() } catch (error) { resource.dispose(); throw error }
      state.resources.push(resource); return resource
    }
    const ui = () => { current(); return workbenchMenuRegistryFor(this.studio) }
    try {
      const resource = await plugin.install({ studio: this.studio, signal: state.controller.signal, config, own,
        service: key => { current(); return this.getService(key) }, provide: (key, value) => { current(); return own(this.provideService(key, value)) },
        registerCommand: (id, handler, commandOptions) => { current(); return own(this.studio.registerCommand(id, handler, commandOptions)) },
        registerComponent: (name, component) => own(ui().registerComponent(name, component)),
        registerUIPart: (part, component, partOptions) => own(ui().registerUIPart(part, component, partOptions)),
        registerShortcut: shortcut => own(ui().shortcuts.registerShortcut(shortcut)), addFonts: fonts => own(ui().addFonts(fonts)),
        createMenu: item => { current(); return own(new FMenu(this.studio, item)) },
        createSubmenu: item => { current(); return own(new FSubmenu(this.studio, item)) },
        openDialog: options => own(ui().ui.open('dialog', options)), openSidebar: options => own(ui().ui.open('sidebar', options)),
        showMessage: options => own(ui().ui.message(typeof options === 'string' ? { content: options } : options)) })
      if (resource) own(resource)
      current(); state.status = 'ready'
      return { dispose: () => { if (this.plugins.get(plugin.id) === state) this.uninstall(plugin.id) } }
    } catch (error) {
      this.release(plugin.id, state); throw error
    }
  }
  installed(): string[] { return [...this.plugins].filter(([, state]) => state.status === 'ready').map(([id]) => id) }
  uninstall(id: string): void {
    this.alive(); const state = this.plugins.get(id); if (!state) return
    if ([...this.plugins.values()].some(item => item.dependencies.includes(id))) throw new Error(`仍有插件依赖 ${id}，请先卸载依赖方。`)
    this.release(id, state)
  }
  private release(id: string, state: Installed): void {
    if (this.plugins.get(id) === state) this.plugins.delete(id)
    state.controller.abort()
    const errors: unknown[] = []
    for (const resource of state.resources.splice(0).reverse()) { try { resource.dispose() } catch (error) { errors.push(error) } }
    this.errors.push(...errors)
    for (const error of errors) {
      this.studio.reportObserverError('LifeCycleChanged', error)
      if (!this.disposed && !this.studio.isDisposed) workbenchMenuRegistryFor(this.studio).reportError(error)
    }
  }
  dispose(): void {
    if (this.disposed) return; this.disposed = true
    for (const [id, state] of [...this.plugins].reverse()) this.release(id, state)
    for (const link of this.transportLinks.splice(0)) link.dispose()
    const keys = new Set([...this.services.keys(), ...this.inherited.keys()])
    this.services.clear(); this.inherited.clear()
    for (const key of keys) this.notifyService(key)
    this.serviceObservers.clear()
  }
}

const registries = new WeakMap<OfficeStudio, OfficePluginRegistry>()
export function officePluginsFor(studio: OfficeStudio): OfficePluginRegistry {
  if (studio.isDisposed) throw new Error('插件实例已释放。')
  let registry = registries.get(studio)
  if (!registry) { registry = new OfficePluginRegistry(studio); registries.set(studio, registry) }
  return registry
}
export function disposeOfficePlugins(studio: OfficeStudio): void { registries.get(studio)?.dispose(); registries.delete(studio) }
