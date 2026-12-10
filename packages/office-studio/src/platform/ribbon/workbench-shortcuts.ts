import type { OfficeStudio } from '../../api/office-studio'
import type { Disposable } from '../../api/events'
import { activePdfUnitId } from '../../api/pdf-facade.ts'

export interface OfficeShortcutDisplay {
  readonly group: string
  readonly groupTitle: string
  readonly title: string
  readonly binding: string
}

export interface OfficeShortcut {
  /** Optional ordered panel group (e.g. "20_review"); ungrouped bindings stay private. */
  group?: string
  groupTitle?: string
  description?: string
  id: string
  binding: string
  commandId: string
  params?: unknown
  priority?: number
  when?: () => boolean
}
interface Key { key: string; ctrl: boolean; meta: boolean; alt: boolean; shift: boolean; mod: boolean }
interface Host { root: HTMLElement; current: () => boolean; resolveUnitId?: () => string | undefined }

function parse(binding: string): Key {
  if (typeof binding !== 'string' || binding.length > 128) throw new TypeError('快捷键无效。')
  const parts = binding.toLowerCase().split('+'), key = parts.pop()!
  if (!key || !parts.every(part => ['ctrl', 'control', 'meta', 'cmd', 'alt', 'shift', 'mod'].includes(part))) throw new TypeError('快捷键无效。')
  return { key: key === 'space' ? ' ' : key === 'esc' ? 'escape' : key, ctrl: parts.includes('ctrl') || parts.includes('control'),
    meta: parts.includes('meta') || parts.includes('cmd'), alt: parts.includes('alt'), shift: parts.includes('shift'), mod: parts.includes('mod') }
}
// Match the same concrete binding that triggerShortcut dispatches. Univer's
// CTRL_COMMAND is platform-dependent; an explicit Ctrl/Meta remains literal.
function isMacHost(root: HTMLElement): boolean {
  return /Mac|iPhone|iPad/u.test(root.ownerDocument.defaultView?.navigator.platform ?? '')
}
function matches(key: Key, event: KeyboardEvent, mac: boolean): boolean {
  return event.key.toLowerCase() === key.key && event.altKey === key.alt && event.shiftKey === key.shift
    && event.ctrlKey === (key.ctrl || key.mod && !mac) && event.metaKey === (key.meta || key.mod && mac)
}
function shortcutEvent(event: KeyboardEvent): boolean { return event.ctrlKey || event.metaKey || event.altKey || /^F\d{1,2}$/u.test(event.key) }

/** ONLYOFFICE web-apps@f79972a4 common/main/lib/util/Shortcuts.js separates
 * delegation from suspension. This registry uses instance roots and owner
 * leases; nested disable owners cannot accidentally resume one another. */
export class FShortcut {
  private readonly registrations: Array<{ token: symbol; definition: OfficeShortcut; key: Key }> = []
  private readonly displayListeners = new Set<() => void>()
  private readonly disabled = new Set<symbol>()
  private readonly hosts: Host[] = []
  private readonly releases = new Set<() => void>()
  private enabled = true
  private disposed = false
  private readonly api: OfficeStudio
  private readonly report: (error: unknown) => void
  constructor(api: OfficeStudio, report: (error: unknown) => void) {
    this.api = api
    this.report = report
  }
  private alive(): void { if (this.disposed || this.api.isDisposed) throw new Error('快捷键实例已释放。') }
  isEnabled(): boolean { return !this.disposed && this.enabled && this.disabled.size === 0 }
  enableShortcut(): this { this.alive(); this.enabled = true; return this }
  disableShortcut(): Disposable {
    this.alive(); const owner = Symbol('shortcut-disable'); this.disabled.add(owner)
    return { dispose: () => { this.disabled.delete(owner) } }
  }
  /** Explicit global switch complements scoped disable leases. */
  setEnabled(enabled: boolean): void { this.alive(); if (typeof enabled !== 'boolean') throw new TypeError('快捷键启停值无效。'); this.enabled = enabled }
  getDisplayShortcuts(): readonly OfficeShortcutDisplay[] {
    return this.registrations.flatMap(({ definition: d }) => d.group && d.groupTitle
      ? [{ group: d.group, groupTitle: d.groupTitle, title: d.description ?? d.id, binding: d.binding }] : [])
  }
  onDisplayShortcutsChanged(listener: () => void): Disposable {
    this.alive()
    this.displayListeners.add(listener)
    return { dispose: () => { this.displayListeners.delete(listener) } }
  }
  private notifyDisplay(): void {
    for (const listener of [...this.displayListeners]) {
      try { listener() } catch (reason) { this.report(reason) }
    }
  }
  registerShortcut(definition: OfficeShortcut): Disposable {
    this.alive()
    if (!definition || typeof definition.id !== 'string' || !definition.id.trim() || typeof definition.commandId !== 'string' || !definition.commandId.trim()
      || definition.when !== undefined && typeof definition.when !== 'function' || definition.priority !== undefined && !Number.isFinite(definition.priority)) throw new TypeError('快捷键注册无效。')
    if (definition.group !== undefined && (typeof definition.group !== 'string' || !/^\d+_.+/u.test(definition.group)
      || typeof definition.groupTitle !== 'string' || !definition.groupTitle.trim())
      || definition.description !== undefined && typeof definition.description !== 'string') throw new TypeError('快捷键面板分组无效。')
    const grouped = definition.group !== undefined
    const key = parse(definition.binding), token = Symbol(definition.id)
    this.registrations.push({ token, key, definition: { ...definition } })
    if (grouped) this.notifyDisplay()
    return { dispose: () => {
      const index = this.registrations.findIndex(item => item.token === token)
      if (index < 0) return
      this.registrations.splice(index, 1)
      if (grouped) this.notifyDisplay()
    } }
  }
  private host(): Host | undefined {
    return [...this.hosts].reverse().find(host => {
      const focused = host.root.ownerDocument.activeElement
      return focused && host.root.contains(focused) && focused.closest('.excel-workbench,.document-workbench,.pdf-workbench') === host.root && host.current()
    })
  }
  bind(root: HTMLElement, current: () => boolean, resolveUnitId?: () => string | undefined): Disposable {
    this.alive(); const host = { root, current, resolveUnitId }; this.hosts.push(host)
    const getUnit = () => {
      if (host.resolveUnitId) return host.resolveUnitId()
      if (root.classList.contains('pdf-workbench')) return activePdfUnitId(this.api)
      return this.api.editor.state.activeKind === 'workbook' ? this.api.activeWorkbookId : this.api.activeDocumentId
    }
    const capture = (event: KeyboardEvent) => {
      if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || event.repeat || this.host() !== host) return
      const focused = root.ownerDocument.activeElement
      if (focused?.matches('input,textarea,[contenteditable="true"]')
        && !focused.closest('.document-input-bridge,.document-story-bridge,.canvas-cell-input')) return
      if (!this.isEnabled()) {
        if (shortcutEvent(event)) { event.preventDefault(); event.stopPropagation() }
        return
      }
      const kind = this.api.editor.state.activeKind, unitId = getUnit()
      const mac = isMacHost(root)
      const selected = this.registrations.filter(item => matches(item.key, event, mac))
        .sort((a, b) => (b.definition.priority ?? 0) - (a.definition.priority ?? 0) || this.registrations.indexOf(b) - this.registrations.indexOf(a))
        .find(item => !item.definition.when || item.definition.when())
      if (!selected || !this.isEnabled() || this.host() !== host || !this.registrations.includes(selected)
        || !unitId || unitId !== getUnit() || (!root.classList.contains('pdf-workbench') && kind !== this.api.editor.state.activeKind)) return
      event.preventDefault(); event.stopPropagation()
      // Common command observers and capability guards still decide whether the
      // operation is permitted. Re-evaluate owner/context after each callback.
      const { commandId, params } = selected.definition
      const targetParams = root.classList.contains('pdf-workbench') && commandId.startsWith('pdf.')
        ? { ...(params && typeof params === 'object' ? params : {}), unitId } : params
      void this.api.executeCommand(commandId, targetParams).catch(this.report)
    }
    const handle = (event: KeyboardEvent) => { try { capture(event) } catch (error) { this.report(error) } }
    root.addEventListener('keydown', handle, true)
    let active = true
    const release = () => { if (!active) return; active = false; root.removeEventListener('keydown', handle, true)
      const index = this.hosts.indexOf(host); if (index >= 0) this.hosts.splice(index, 1); this.releases.delete(release) }
    this.releases.add(release)
    return { dispose: release }
  }
  triggerShortcut(binding: string): boolean {
    this.alive(); const key = parse(binding), host = this.host()
    if (!this.isEnabled() || !host) return false
    const ctor = host.root.ownerDocument.defaultView?.KeyboardEvent
    if (!ctor) return false
    const mac = isMacHost(host.root)
    return this.dispatchShortcutEvent(new ctor('keydown', { key: key.key, ctrlKey: key.ctrl || key.mod && !mac,
      metaKey: key.meta || key.mod && mac, altKey: key.alt, shiftKey: key.shift, bubbles: true, cancelable: true }))
  }
  dispatchShortcutEvent(event: KeyboardEvent): boolean {
    this.alive(); const host = this.host()
    if (!this.isEnabled() || !host || event.isComposing || event.keyCode === 229 || event.defaultPrevented || event.repeat) return false
    const target = host.root.ownerDocument.activeElement, ctor = host.root.ownerDocument.defaultView?.KeyboardEvent
    if (!target || !ctor) return false
    const copy = new ctor('keydown', { key: event.key, code: event.code, ctrlKey: event.ctrlKey, metaKey: event.metaKey,
      altKey: event.altKey, shiftKey: event.shiftKey, bubbles: true, cancelable: true })
    target.dispatchEvent(copy)
    return copy.defaultPrevented
  }
  dispose(): void { if (this.disposed) return; this.disposed = true
    for (const release of this.releases) release()
    this.registrations.length = 0; this.notifyDisplay(); this.displayListeners.clear(); this.disabled.clear(); this.hosts.length = 0 }
}
