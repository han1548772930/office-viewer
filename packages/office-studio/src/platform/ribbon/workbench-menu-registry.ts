import { shallowRef, type Component, type ComputedRef, type InjectionKey } from 'vue'
import type { OfficeStudio } from '../../api/office-studio'
import type { Disposable } from '../../api/events'
import { workbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { pdfUnitsFor } from '../../api/pdf-facade.ts'
import { WorkbenchFontCatalog, type OfficeFontCatalogInput } from './workbench-font-catalog'
import type { OfficeFontList } from './ribbon-fonts'
import { FShortcut } from './workbench-shortcuts'
import { WorkbenchUIExtensions, type OfficeUIPartOptions } from './workbench-ui-extensions'
import { isRibbonVariant, type RibbonGridLayout, type RibbonGroup, type RibbonItem, type RibbonTab, type RibbonVariant } from './ribbon-schema'

export const INVOKE_WORKBENCH_MENU = 'ui.operation.invoke-facade-menu'
export const BuiltInUIPart = Object.freeze({ GLOBAL: 'global', HEADER: 'header', HEADER_MENU: 'header-menu', CONTENT: 'content', FOOTER: 'footer',
  LEFT_SIDEBAR: 'left-sidebar', FLOATING: 'floating', UNIT: 'unit', CUSTOM_HEADER: 'custom-header', CUSTOM_LEFT: 'custom-left',
  CUSTOM_RIGHT: 'custom-right', CUSTOM_FOOTER: 'custom-footer', TOOLBAR: 'toolbar' } as const)
export type WorkbenchUiPart = typeof BuiltInUIPart[keyof typeof BuiltInUIPart]
export interface WorkbenchMenuItem {
  id: string; title: string; icon?: string; tooltip?: string; order?: number; gridLayout?: RibbonGridLayout
  action?: string | (() => void); groups?: WorkbenchMenuItem[][]
  params?: WorkbenchMenuOverride['params']
}
export interface WorkbenchMenuOverride {
  title?: string; tooltip?: string; description?: string; icon?: string; commandId?: string; subId?: string;
  hidden?: boolean; disabled?: boolean; activated?: boolean; order?: number; gridLayout?: RibbonGridLayout;
  params?: Record<string, unknown> | (() => Record<string, unknown> | undefined)
}
export type WorkbenchMenuConfig = Record<string, WorkbenchMenuOverride>
interface MenuMount { path: string[]; items: WorkbenchMenuItem[]; owners: Map<string, Array<{ token: symbol; item: WorkbenchMenuItem }>> }
interface MenuInvocation { path: string[]; itemIds: string[]; unitId?: string }
export const WorkbenchMenuRegistryKey: InjectionKey<ComputedRef<WorkbenchMenuRegistry | undefined>> = Symbol('WorkbenchMenuRegistry')

const tabAliases: Record<string, string> = { home: 'start' }
const groupAliases: Record<string, string> = { clipboard: 'history', font: 'format', editing: 'others', 'doc-history': 'history',
  'doc-font': 'format', 'doc-layout': 'layout', 'doc-paragraph': 'layout', 'doc-others': 'others', 'doc-home-extensions': 'others', 'doc-insert-media': 'media',
  'doc-insert-content': 'edit', 'doc-insert-extensions': 'others', 'doc-view': 'display', 'data-tools': 'others' }
const cloneItem = (item: WorkbenchMenuItem): WorkbenchMenuItem => ({ ...item, ...(item.gridLayout ? { gridLayout: { ...item.gridLayout } } : {}),
  ...(item.groups ? { groups: item.groups.map(group => group.map(cloneItem)) } : {}) })
const sorted = <T extends { order?: number }>(items: readonly T[]): T[] => items.map((item, index) => ({ item, index }))
  .sort((a, b) => (a.item.order ?? 0) - (b.item.order ?? 0) || a.index - b.index).map(entry => entry.item)
const samePath = (a: readonly string[], b: readonly string[]) => a.length === b.length && a.every((value, index) => value === b[index])
function invocationInput(value: unknown): MenuInvocation {
  if (!value || typeof value !== 'object' || Array.isArray(value) || ![Object.prototype, null].includes(Object.getPrototypeOf(value))) throw new TypeError('菜单调用目标无效。')
  const descriptors = Object.getOwnPropertyDescriptors(value)
  if (Object.getOwnPropertySymbols(value).length || Object.keys(descriptors).some(key => key !== 'path' && key !== 'itemIds' && key !== 'unitId')) throw new TypeError('菜单调用目标无效。')
  const read = (key: 'path' | 'itemIds'): string[] => {
    const descriptor = descriptors[key]
    if (!descriptor?.enumerable || !('value' in descriptor) || !Array.isArray(descriptor.value) || !descriptor.value.length || descriptor.value.length > 128) throw new TypeError('菜单调用目标无效。')
    const result: string[] = []
    for (let index = 0; index < descriptor.value.length; index++) {
      const property = Object.getOwnPropertyDescriptor(descriptor.value, String(index))
      if (!property?.enumerable || !('value' in property) || typeof property.value !== 'string' || !property.value.trim()) throw new TypeError('菜单调用目标无效。')
      result.push(property.value)
    }
    return result
  }
  const unit = descriptors.unitId
  if (unit && (!unit.enumerable || !('value' in unit) || typeof unit.value !== 'string' || !unit.value.trim())) {
    throw new TypeError('菜单工作台无效。')
  }
  return { path: read('path'), itemIds: read('itemIds'), ...(unit ? { unitId: unit.value } : {}) }
}

/** Registry belongs to OfficeStudio, so UI extensions follow every mounted unit
 * and remain outside document snapshots and content undo history. */
export class WorkbenchMenuRegistry {
  readonly version = shallowRef(0)
  readonly ribbonType = shallowRef<RibbonVariant>()
  readonly error = shallowRef('')
  readonly shortcuts: FShortcut
  readonly ui: WorkbenchUIExtensions
  private readonly mounts: MenuMount[] = []
  private readonly overrides = new Map<string, WorkbenchMenuOverride>()
  private readonly visibility = new Map<WorkbenchUiPart, boolean>()
  private readonly components = new Map<string, Array<{ owner: symbol; component: Component }>>()
  private readonly fontCatalog = new WorkbenchFontCatalog(() => this.alive(), () => this.changed())
  private readonly registration: Disposable
  private disposed = false
  private readonly api: OfficeStudio
  constructor(api: OfficeStudio) {
    this.api = api

    this.shortcuts = new FShortcut(api, error => this.reportError(error))
    this.ui = new WorkbenchUIExtensions(() => this.alive(), () => this.changed(),
      () => api.editor.state.activeKind === 'workbook' ? api.activeWorkbookId : api.activeDocumentId, error => this.reportError(error))
    this.registration = api.registerCommand<unknown, Promise<unknown>>(INVOKE_WORKBENCH_MENU, params => this.invoke(params))
  }
  private changed(): void { this.version.value++ }
  private alive(): void { if (this.disposed || this.api.isDisposed) throw new Error('工作台已释放。') }
  append(path: string | string[], item: WorkbenchMenuItem): Disposable {
    this.alive()
    const parts = typeof path === 'string' ? path.split('|') : [...path]
    if (!parts.length || parts.some(part => typeof part !== 'string' || !part.trim())) throw new TypeError('菜单挂载路径无效。')
    if (parts.includes(item.id)) throw new TypeError('菜单不能挂载到自身的子路径。')
    let mount = this.mounts.find(entry => samePath(entry.path, parts))
    if (!mount) { mount = { path: parts, items: [], owners: new Map() }; this.mounts.push(mount) }
    const at = mount.items.findIndex(previous => previous.id === item.id), next = cloneItem(item), token = Symbol(item.id)
    const owners = mount.owners.get(item.id) ?? []; owners.push({ token, item: next }); mount.owners.set(item.id, owners)
    if (at < 0) mount.items.push(next)
    else mount.items[at] = next
    this.changed()
    const target = mount
    return { dispose: () => {
      const stack = target.owners.get(item.id), owner = stack?.findIndex(entry => entry.token === token) ?? -1
      if (!stack || owner < 0) return
      stack.splice(owner, 1)
      const index = target.items.findIndex(entry => entry.id === item.id)
      if (stack.length) { if (index >= 0) target.items[index] = stack.at(-1)!.item }
      else { target.owners.delete(item.id); if (index >= 0) target.items.splice(index, 1) }
      if (!target.items.length) { const index = this.mounts.indexOf(target); if (index >= 0) this.mounts.splice(index, 1) }
      this.changed()
    } }
  }
  updateMenuConfig(config: WorkbenchMenuConfig): void {
    this.alive()
    if (!config || typeof config !== 'object' || Array.isArray(config)) throw new TypeError('菜单配置必须是对象。')
    const entries = Object.entries(config).map(([id, value]) => {
      if (!id.trim() || !value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('菜单配置条目无效。')
      for (const flag of [value.hidden, value.disabled, value.activated]) if (flag !== undefined && typeof flag !== 'boolean') throw new TypeError('菜单状态必须是布尔值。')
      if (value.order !== undefined && !Number.isFinite(value.order)) throw new TypeError('菜单顺序无效。')
      return [id, { ...value, ...(value.gridLayout ? { gridLayout: { ...value.gridLayout } } : {}) }] as const
    })
    for (const [id, value] of entries) this.overrides.set(id, { ...this.overrides.get(id), ...value })
    this.changed()
  }
  setRibbonType(value: RibbonVariant): void { this.alive(); if (!isRibbonVariant(value)) throw new TypeError('功能区布局无效。'); this.ribbonType.value = value }
  setUIVisible(part: WorkbenchUiPart, visible: boolean): void {
    this.alive()
    if (!Object.values(BuiltInUIPart).includes(part) || typeof visible !== 'boolean') throw new TypeError('界面显隐参数无效。')
    this.visibility.set(part, visible); this.changed()
  }
  isUIVisible(part: WorkbenchUiPart): boolean { void this.version.value; return this.visibility.get(part) !== false }
  registerComponent(name: string, component: Component, options: { override?: boolean } = {}): Disposable {
    this.alive()
    if (!name.trim() || !component || !['object', 'function'].includes(typeof component)) throw new TypeError('组件注册参数无效。')
    if (options.override === false && this.components.has(name)) throw new Error(`组件已注册：${name}`)
    const owner = Symbol(name)
    const stack = this.components.get(name) ?? []
    stack.push({ owner, component }); this.components.set(name, stack); this.changed()
    let active = true
    return { dispose: () => { if (!active) return; active = false
      const current = this.components.get(name), index = current?.findIndex(item => item.owner === owner) ?? -1
      if (!current || index < 0) return
      current.splice(index, 1); if (!current.length) this.components.delete(name); this.changed() } }
  }
  getComponent(name: string): Component | undefined { void this.version.value; return this.components.get(name)?.at(-1)?.component }
  hasComponent(name: string): boolean { return this.getComponent(name) !== undefined }
  componentNames(): string[] { void this.version.value; return [...this.components.keys()] }
  addFonts(fonts: readonly OfficeFontCatalogInput[]): Disposable { return this.fontCatalog.add(fonts) }
  fonts(base?: OfficeFontList): OfficeFontList { void this.version.value; return this.fontCatalog.merge(base) }
  registerUIPart(part: WorkbenchUiPart, component: string | Component, options?: OfficeUIPartOptions): Disposable {
    if (!Object.values(BuiltInUIPart).includes(part)) throw new TypeError('界面位置无效。')
    return this.ui.register(part, component, options)
  }
  getMenuConfig(id: string, commandId?: string): WorkbenchMenuOverride | undefined {
    void this.version.value
    const config = this.aliasConfig(commandId, id)
    return config ? { ...config } : undefined
  }
  private itemOverride(item: WorkbenchMenuItem): WorkbenchMenuItem & WorkbenchMenuOverride { return { ...item, ...this.overrides.get(item.id) } }
  private commandState(item: RibbonItem, commandId = item.commandId ?? item.popupCommandId, unitId?: string): RibbonItem {
    const reasons = [...item.disabledReasons ?? [], ...(commandId ? this.api.getCommandDisabledReasons(commandId, unitId) : [])]
    if (item.disabled) reasons.unshift({ id: 'editor-context', message: item.disabledReason ?? '当前编辑上下文不可执行此操作' })
    const unique = [...new Map(reasons.map(reason => [JSON.stringify([reason.id, reason.message]), reason])).values()]
    return { ...item, disabled: item.disabled || unique.length > 0,
      ...(unique.length ? { disabledReasons: unique, disabledReason: [...new Set(unique.map(reason => reason.message))].join('；') } : {}),
      ...(item.options ? { options: item.options.map(option => ({ ...option, disabled: option.disabled
        || this.api.getCommandDisabledReasons(option.commandId ?? commandId ?? '', unitId).length > 0 })) } : {}) }
  }
  private item(item: WorkbenchMenuItem, path: string[], ancestors: string[] = [], depth = 0, unitId?: string): RibbonItem {
    if (depth > 64) throw new RangeError('菜单嵌套过深或存在循环挂载。')
    const configured = this.itemOverride(item), itemIds = [...ancestors, item.id]
    const declared = item.groups?.flatMap((group, index) => {
      const visible = sorted(group.map(child => this.itemOverride(child))).filter(child => !child.hidden)
      return [...(index && visible.length ? [{ id: `${item.id}-group-${index}`, title: '', type: 'button' as const, separator: true }] : []),
        ...visible.map(child => this.item(child, path, itemIds, depth + 1, unitId))]
    })
    const mounted = this.items([[...path, ...itemIds]], true, depth + 1, unitId)
    const children = declared || mounted.length ? [...(declared ?? []), ...mounted] : undefined
    return this.commandState({ id: item.id, title: configured.title, tooltip: configured.tooltip, type: item.groups ? 'menu' : 'button',
      icon: configured.icon ? this.getComponent(configured.icon) : undefined, order: configured.order, gridLayout: configured.gridLayout,
      hidden: configured.hidden, disabled: configured.disabled, activated: configured.activated,
      ...(children ? { type: 'menu' as const, children } : { commandId: INVOKE_WORKBENCH_MENU, params: { path: [...path], itemIds } satisfies MenuInvocation }) },
      configured.commandId ?? (typeof configured.action === 'string' ? configured.action : INVOKE_WORKBENCH_MENU), unitId)
  }
  private matching(paths: readonly string[][]): MenuMount[] {
    return this.mounts.filter(mount => paths.some(path => mount.path.length <= path.length
      && samePath(mount.path, path.slice(path.length - mount.path.length))))
  }
  private items(paths: readonly string[][], nested = false, depth = 0, unitId?: string): RibbonItem[] {
    return this.matching(paths).filter(mount => !nested || mount.path.length > 1 || !mount.path[0]?.startsWith('ribbon.'))
      .flatMap(mount => sorted(mount.items.map(item => this.itemOverride(item))).map(item => this.item(item, mount.path, [], depth, unitId)))
  }
  // Local aliases and reference keys describe the same control. A cosmetic
  // override must not undo a restriction supplied through the other key.
  private aliasConfig(...keys: Array<string | undefined>): WorkbenchMenuOverride | undefined {
    let result: WorkbenchMenuOverride | undefined
    for (const key of keys) {
      const value = key && this.overrides.get(key)
      if (!value) continue
      const restricted = result?.disabled || value.disabled, hidden = result?.hidden || value.hidden
      result = { ...result, ...value }
      if (restricted) result.disabled = true
      if (hidden) result.hidden = true
    }
    return result
  }
  private overrideItem(item: RibbonItem, path: string[] = [], unitId?: string, publicPath = path): RibbonItem {
    const config = this.aliasConfig(item.id, item.menuId)
    const childPath = [...path, item.id], publicChild = [...publicPath, item.menuId ?? item.id]
    const mounted = path.length ? this.items([childPath, publicChild], true, 0, unitId) : []
    const children = item.children?.map(child => this.overrideItem(child, childPath, unitId, publicChild))
    const reasons = [...item.disabledReasons ?? []]
    if (item.disabled) reasons.push({ id: 'editor-context', message: item.disabledReason ?? '当前编辑上下文不可执行此操作' })
    const original = item.commandId ?? item.popupCommandId
    if (original && config?.commandId && original !== config.commandId) reasons.push(...this.api.getCommandDisabledReasons(original, unitId))
    if (config?.disabled) reasons.push({ id: 'menu-configuration', message: config.description ?? '菜单配置已禁用此操作' })
    return this.commandState({ ...item, ...(config ? { ...config, icon: config.icon ? this.getComponent(config.icon) : item.icon } : {}),
      hidden: item.hidden || config?.hidden, disabled: Boolean(item.disabled || config?.disabled), disabledReasons: reasons,
      ...(children || mounted.length ? { type: item.type === 'button' ? 'menu' as const : item.type, children: [...(children ?? []), ...mounted] } : {}) }, undefined, unitId)
  }
  decorateItems(items: readonly RibbonItem[], unitId?: string): RibbonItem[] { void this.version.value; return items.map(item => this.overrideItem(item, [], unitId)) }
  decorateTabs(tabs: readonly RibbonTab[], unitId?: string): RibbonTab[] {
    void this.version.value
    const result = tabs.map(tab => {
      const canonicalTab = `ribbon.${tabAliases[tab.id] ?? tab.id}`
      const publicTab = tab.menuId ?? canonicalTab
      const tabConfig = tab.menuId ? this.aliasConfig(tab.id, canonicalTab, publicTab) : this.overrides.get(canonicalTab) ?? this.overrides.get(tab.id)
      const injectedGroups = new Set<string>()
      const groups: RibbonGroup[] = tab.groups.map(group => {
        const canonical = `${canonicalTab}.${groupAliases[group.id] ?? group.id}`
        const publicGroup = group.menuId ?? canonical
        const groupConfig = group.menuId ? this.aliasConfig(group.id, canonical, publicGroup) : this.overrides.get(canonical) ?? this.overrides.get(group.id)
        const path = ['ribbon', canonicalTab, canonical], publicPath = ['ribbon', publicTab, publicGroup]
        const extensions = injectedGroups.has(canonical) ? [] : this.items([path, publicPath], false, 0, unitId)
        injectedGroups.add(canonical)
        injectedGroups.add(publicGroup)
        return { ...group, ...(groupConfig ? { hidden: groupConfig.hidden ?? group.hidden, order: groupConfig.order ?? group.order, title: groupConfig.title ?? group.title } : {}),
          items: [...group.items.map(item => this.overrideItem(item, path, unitId, publicPath)), ...extensions] }
      })
      // Public groups may be added before an editor has an item in that group.
      for (const mount of this.mounts) {
        const end = mount.path.at(-1)!
        if (!/^ribbon\.[^.]+\.[^.]+$/.test(end)) continue
        if (!end.startsWith(`${canonicalTab}.`) || injectedGroups.has(end) || groups.some(group => group.id === end || `${canonicalTab}.${groupAliases[group.id] ?? group.id}` === end)) continue
        const config = this.overrides.get(end)
        groups.push({ id: end, title: config?.title ?? '扩展', hidden: config?.hidden, order: config?.order ?? 100,
          items: this.items([[canonicalTab, end], ['ribbon', canonicalTab, end]], false, 0, unitId) })
      }
      return { ...tab, ...(tabConfig ? { title: tabConfig.title ?? tab.title, hidden: tabConfig.hidden ?? tab.hidden, order: tabConfig.order ?? tab.order } : {}), groups }
    })
    for (const mount of this.mounts) {
      const end = mount.path.at(-1)!, match = /^ribbon\.([^.]+)\./.exec(end)
      if (!match || result.some(tab => (tabAliases[tab.id] ?? tab.id) === match[1])) continue
      const id = match[1]!, canonicalTab = `ribbon.${id}`, config = this.overrides.get(canonicalTab)
      const groupIds = [...new Set(this.mounts.map(entry => entry.path.at(-1)!).filter(key => key.startsWith(`${canonicalTab}.`)))]
      result.push({ id, title: config?.title ?? '扩展', hidden: config?.hidden, order: config?.order ?? 100,
        groups: groupIds.map(key => ({ id: key, title: this.overrides.get(key)?.title, hidden: this.overrides.get(key)?.hidden,
          order: this.overrides.get(key)?.order, items: this.items([[canonicalTab, key], ['ribbon', canonicalTab, key]], false, 0, unitId) })) })
    }
    return result
  }
  contextGroups(position: string, unitId?: string, aliases: readonly string[] = []): RibbonGroup[] {
    void this.version.value
    const positionsOnly = new Set(['contextMenu.mainArea', 'contextMenu.colHeader', 'contextMenu.rowHeader', 'contextMenu.footerTabs', 'contextMenu.footerMenu', 'contextMenu.paragraph', 'contextMenu.drawing'])
    const roots = [position, ...aliases]
    const candidates = this.mounts.map(mount => mount.path.at(-1)!).filter(id => id.startsWith('contextMenu.')
      && (!positionsOnly.has(id) || roots.includes(id)))
    const groups: RibbonGroup[] = []
    for (const id of new Set(candidates)) {
      const paths = roots.map(root => ['contextMenu', root, id])
      const items = this.items(paths, false, 0, unitId)
      if (!items.length) continue
      const config = this.overrides.get(id)
      groups.push({ id, title: config?.title, hidden: config?.hidden, order: config?.order,
        items: config?.disabled ? items.map(item => ({ ...item, disabled: true })) : items })
    }
    return sorted(groups)
  }
  execute(params: unknown, unitId?: string): Promise<unknown> {
    this.alive()
    if (!unitId) return this.api.executeCommand(INVOKE_WORKBENCH_MENU, params)
    const request = { ...invocationInput(params), unitId }
    const target = this.captureInvocation(request), guard = workbookCommandGuard(params)
    return pdfUnitsFor(this.api).executeMenuCommand(this.api, INVOKE_WORKBENCH_MENU, request, () => { guard?.(); target.assertCurrent() })
  }
  private async invoke(params: unknown): Promise<unknown> {
    this.alive()
    const { path, itemIds, unitId } = invocationInput(params)
    const mount = this.mounts.find(entry => samePath(entry.path, path))
    let siblings = mount?.items, selected: WorkbenchMenuItem | undefined
    for (const id of itemIds) {
      selected = siblings?.find(item => item.id === id)
      if (!selected) return false
      const config = this.itemOverride(selected)
      if (config.disabled || config.hidden) return false
      siblings = selected.groups?.flat()
    }
    if (!selected || selected.groups) return false
    for (const key of path) if (this.overrides.get(key)?.disabled || this.overrides.get(key)?.hidden) return false
    const config = this.itemOverride(selected), action = config.commandId ?? selected.action
    if (typeof action === 'function') { await action(); return true }
    if (typeof action !== 'string') return false
    const target = unitId && action.startsWith('pdf.') ? this.captureInvocation(params) : undefined
    const configuredParams = typeof config.params === 'function' ? config.params() : config.params
    if (target) {
      const commandParams = { ...configuredParams, unitId }
      target.assertCurrent()
      // Capture the same menu owner through the asynchronous command dispatch.
      const version = this.version.value
      return pdfUnitsFor(this.api).executeMenuCommand(this.api, action, commandParams, target.assertCurrent, () => {
        this.alive()
        if (version !== this.version.value) throw new DOMException('PDF menu changed.', 'AbortError')
      })
    }
    return this.api.executeCommand(action, configuredParams)
  }
  reportError(error: unknown): void { this.error.value = error instanceof Error ? error.message : String(error) }
  captureInvocation(params: unknown): { unitId: string; assertCurrent(): void } {
    this.alive()
    const invocation = invocationInput(params)
    const guard = workbookCommandGuard(params)
    if (invocation.unitId) {
      const context = pdfUnitsFor(this.api).captureView(invocation.unitId)
      const registrationVersion = this.version.value, signature = JSON.stringify(invocation)
      return { unitId: invocation.unitId, assertCurrent: () => {
        this.alive()
        guard?.()
        context.assertCurrent()
        if (registrationVersion !== this.version.value || signature !== JSON.stringify(invocationInput(params))) {
          throw new Error('菜单的工作台、参数、内容或权限已更改。')
        }
      } }
    }
    const kind = this.api.editor.state.activeKind, unitId = kind === 'workbook' ? this.api.activeWorkbookId : this.api.activeDocumentId,
      owner = kind === 'workbook' ? this.api.getWorkbookModel(unitId) : this.api.getDocumentModel(unitId),
      revision = kind === 'workbook' ? this.api.getWorkbookRevision(unitId) : this.api.getDocumentRevision(unitId),
      savepoint = this.api.editor.history.captureSavepoint(unitId), userId = this.api.currentUserId,
      registrationVersion = this.version.value, signature = JSON.stringify(invocationInput(params))
    return { unitId, assertCurrent: () => {
      this.alive()
      guard?.()
      invocationInput(params)
      if (kind !== this.api.editor.state.activeKind || unitId !== (kind === 'workbook' ? this.api.activeWorkbookId : this.api.activeDocumentId)
        || owner !== (kind === 'workbook' ? this.api.getWorkbookModel(unitId) : this.api.getDocumentModel(unitId))
        || revision !== (kind === 'workbook' ? this.api.getWorkbookRevision(unitId) : this.api.getDocumentRevision(unitId))
        || savepoint.generation !== this.api.editor.history.captureSavepoint(unitId).generation || userId !== this.api.currentUserId
        || registrationVersion !== this.version.value || signature !== JSON.stringify(invocationInput(params))) throw new Error('菜单的工作台、参数、内容或权限已更改。')
    } }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.registration.dispose()
    for (const mount of this.mounts) { mount.items.length = 0; mount.owners.clear() }
    this.mounts.length = 0
    this.shortcuts.dispose()
    this.ui.dispose()
    this.overrides.clear(); this.visibility.clear(); this.components.clear(); this.fontCatalog.clear(); this.changed() }
}

const registries = new WeakMap<OfficeStudio, WorkbenchMenuRegistry>()
export function workbenchMenuRegistryFor(api: OfficeStudio): WorkbenchMenuRegistry {
  let registry = registries.get(api)
  if (!registry) { registry = new WorkbenchMenuRegistry(api); registries.set(api, registry) }
  return registry
}
export function disposeWorkbenchMenuRegistry(api: OfficeStudio): void { registries.get(api)?.dispose(); registries.delete(api) }
