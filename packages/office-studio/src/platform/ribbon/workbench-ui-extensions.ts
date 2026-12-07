import type { Component } from 'vue'
import type { Disposable } from '../../api/events'
import type { WorkbenchUiPart } from './workbench-menu-registry'

export interface OfficeUIPartOptions { id?: string; unitId?: string; order?: number; props?: Record<string, unknown> }
export interface OfficeUIContent { label: string; props?: Record<string, unknown> }
export interface OfficeOverlayOptions {
  id?: string; unitId?: string; title?: string; width?: number; component?: string | Component
  children?: OfficeUIContent; props?: Record<string, unknown>; onClose?: () => void; onOpen?: () => void
}
export interface OfficeMessageOptions { id?: string; unitId?: string; content: string; type?: 'info' | 'success' | 'warning' | 'error' | 'loading'; duration?: number; onClose?: () => void }
export interface OfficeUIPartEntry extends OfficeUIPartOptions { id: string; token: symbol; part: WorkbenchUiPart; component: string | Component }
export interface OfficeOverlayEntry extends OfficeOverlayOptions { id: string; token: symbol; unitId: string; kind: 'sidebar' | 'dialog'; open: boolean; component: string | Component; opened: boolean }
export interface OfficeMessageEntry extends OfficeMessageOptions { id: string; token: symbol; unitId: string }

/** All entries belong to the studio, not its author model or undo history. */
export class WorkbenchUIExtensions {
  readonly parts: OfficeUIPartEntry[] = []
  readonly overlays: OfficeOverlayEntry[] = []
  readonly messages: OfficeMessageEntry[] = []
  private readonly hosts: Array<{ unitId: string; token: symbol }> = []
  private serial = 0
  private disposed = false
  private readonly alive: () => void
  private readonly changed: () => void
  private readonly currentUnit: () => string
  private readonly report: (error: unknown) => void
  constructor(alive: () => void, changed: () => void,
    currentUnit: () => string, report: (error: unknown) => void) {
    this.alive = alive
    this.changed = changed
    this.currentUnit = currentUnit
    this.report = report
  }
  private checkAlive(): void { if (this.disposed) throw new Error('UI 扩展实例已释放。'); this.alive() }
  private callback(run?: () => void): void { try { run?.() } catch (error) { this.report(error) } }
  register(part: WorkbenchUiPart, component: string | Component, options: OfficeUIPartOptions = {}): Disposable {
    this.checkAlive(); this.checkComponent(component)
    if (options.order !== undefined && !Number.isFinite(options.order)) throw new TypeError('UI 扩展顺序无效。')
    const entry = { ...options, props: { ...options.props }, id: options.id ?? `part-${++this.serial}`, token: Symbol('part'), part, component }
    this.parts.push(entry); this.changed()
    return { dispose: () => { const index = this.parts.indexOf(entry); if (index >= 0) { this.parts.splice(index, 1); this.changed() } } }
  }
  private checkComponent(component: string | Component | undefined): asserts component is string | Component {
    if (!component || typeof component !== 'string' && typeof component !== 'object' && typeof component !== 'function') throw new TypeError('UI 扩展需要组件或组件标签。')
  }
  open(kind: 'sidebar' | 'dialog', options: OfficeOverlayOptions): Disposable {
    this.checkAlive()
    const component = options.component ?? options.children?.label; this.checkComponent(component)
    if (options.width !== undefined && (!Number.isFinite(options.width) || options.width < 160 || options.width > 4096)) throw new TypeError('浮层宽度无效。')
    const id = options.id ?? `${kind}-${++this.serial}`, unitId = options.unitId ?? this.currentUnit()
    const previous = this.overlays.find(entry => entry.id === id && entry.unitId === unitId)
    const entry: OfficeOverlayEntry = { ...options, props: { ...options.children?.props, ...options.props }, id, unitId, kind, component, token: Symbol(id), open: true, opened: false }
    // Publish the replacement before user callbacks; a reentrant open is newer
    // and may replace this entry without leaving two owners for the same ID.
    this.overlays.push(entry)
    if (previous) this.finish(previous)
    else this.changed()
    this.checkAlive()
    return { dispose: () => this.close(entry) }
  }
  opened(entry: OfficeOverlayEntry): void { if (!entry.opened && this.overlays.includes(entry)) { entry.opened = true; this.callback(entry.onOpen) } }
  close(entry: OfficeOverlayEntry): void { if (!this.overlays.includes(entry) || !entry.open) return; entry.open = false; this.changed()
    if (!this.hosts.some(host => host.unitId === entry.unitId)) this.finish(entry) }
  finish(entry: OfficeOverlayEntry): void {
    const index = this.overlays.indexOf(entry)
    if (index < 0) return
    this.overlays.splice(index, 1); this.changed(); this.callback(entry.onClose)
  }
  message(options: OfficeMessageOptions): Disposable {
    this.checkAlive()
    if (!options || typeof options.content !== 'string' || options.content.length > 65_536
      || options.type !== undefined && !['info', 'success', 'warning', 'error', 'loading'].includes(options.type)
      || options.duration !== undefined && (!Number.isFinite(options.duration) || options.duration < 0 || options.duration > 86_400)) throw new TypeError('消息内容、类型或时长无效。')
    const id = options.id ?? `message-${++this.serial}`, unitId = options.unitId ?? this.currentUnit()
    const previous = this.messages.find(entry => entry.id === id && entry.unitId === unitId)
    const entry = { ...options, id, unitId, token: Symbol(id) }; this.messages.push(entry)
    if (previous) this.finishMessage(previous)
    else this.changed()
    this.checkAlive()
    return { dispose: () => this.finishMessage(entry) }
  }
  finishMessage(entry: OfficeMessageEntry): void {
    const index = this.messages.indexOf(entry)
    if (index >= 0) { this.messages.splice(index, 1); this.changed(); this.callback(entry.onClose) }
  }
  bindHost(unitId: string): Disposable & { token: symbol } {
    this.checkAlive(); const entry = { unitId, token: Symbol('ui-host') }; this.hosts.push(entry); this.changed()
    return { token: entry.token, dispose: () => {
      const index = this.hosts.indexOf(entry); if (index < 0) return
      this.hosts.splice(index, 1)
      if (!this.hosts.some(host => host.unitId === unitId)) {
        for (const overlay of [...this.overlays]) if (overlay.unitId === unitId) this.finish(overlay)
        for (const message of [...this.messages]) if (message.unitId === unitId) this.finishMessage(message)
      }
      this.changed()
    } }
  }
  ownsHost(unitId: string, token: symbol): boolean { return this.hosts.filter(host => host.unitId === unitId).at(-1)?.token === token }
  dispose(): void {
    if (this.disposed) return; this.disposed = true
    for (const entry of [...this.overlays]) this.finish(entry)
    for (const entry of [...this.messages]) this.finishMessage(entry)
    this.parts.length = 0; this.hosts.length = 0; this.changed()
  }
}
