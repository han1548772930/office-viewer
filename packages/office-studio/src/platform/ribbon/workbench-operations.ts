import type { Disposable } from '../../api/events'
import type { WorkbenchMenuRegistry } from './workbench-menu-registry'

export const OPEN_FEATURE_SEARCH = 'ui.operation.open-feature-search'
export const TOGGLE_SHORTCUT_PANEL = 'base-ui.operation.toggle-shortcut-panel'
export const OPEN_OFFICE_SIGNATURES = 'office.operation.open-signatures'

export type WorkbenchUiOperation = typeof OPEN_FEATURE_SEARCH | typeof TOGGLE_SHORTCUT_PANEL | typeof OPEN_OFFICE_SIGNATURES
export type WorkbenchUiOperationHandler = (id: WorkbenchUiOperation) => boolean

export interface WorkbenchUiHost {
  extensions?: WorkbenchMenuRegistry
  contextPosition?: string
  menuUnitId?: string
  canExecute?: (id: WorkbenchUiOperation) => boolean
  bind: (run: WorkbenchUiOperationHandler, context?: WorkbenchUiContext) => Disposable & { execute?: WorkbenchUiOperationHandler }
  execute: WorkbenchUiOperationHandler
}

export interface WorkbenchUiContext { current(): boolean; focused(): boolean }
interface WorkbenchUiBinding { run: WorkbenchUiOperationHandler; context?: WorkbenchUiContext }

/** A toolbar request names its own mount; an untargeted API request needs an
 * unambiguous live mount. Never let the last mounted mirror steal the command. */
export class WorkbenchUiBindings {
  private readonly mounts = new Map<string, Set<WorkbenchUiBinding>>()
  private readonly requests = new WeakMap<object, WorkbenchUiBinding | undefined>()
  bind(unitId: string, run: WorkbenchUiOperationHandler, context?: WorkbenchUiContext) {
    const mounts = this.mounts.get(unitId) ?? new Set<WorkbenchUiBinding>()
    const binding = { run, context }
    mounts.add(binding)
    this.mounts.set(unitId, mounts)
    return { binding, dispose: () => {
      mounts.delete(binding)
      if (!mounts.size && this.mounts.get(unitId) === mounts) this.mounts.delete(unitId)
    } }
  }
  request(unitId: string, binding?: WorkbenchUiBinding) {
    const params = Object.freeze({ unitId })
    this.requests.set(params, binding)
    return params
  }
  resolve(unitId: string, params: unknown) {
    const mounts = this.mounts.get(unitId)
    if (!mounts) return
    if (params && typeof params === 'object' && this.requests.has(params)) {
      const binding = this.requests.get(params)
      return binding && mounts.has(binding) && binding.context?.current() !== false ? binding : undefined
    }
    const available = [...mounts].filter(binding => binding.context?.current() !== false)
    if (available.length === 1) return available[0]
    const focused = available.filter(binding => binding.context?.focused())
    return focused.length === 1 ? focused[0] : undefined
  }
  clear() { this.mounts.clear() }
}

export function isWorkbenchUiOperation(id: string): id is WorkbenchUiOperation {
  return id === OPEN_FEATURE_SEARCH || id === TOGGLE_SHORTCUT_PANEL || id === OPEN_OFFICE_SIGNATURES
}

export function workbenchUiShortcut(event: KeyboardEvent): WorkbenchUiOperation | undefined {
  if (event.defaultPrevented || event.repeat || event.isComposing || event.keyCode === 229
    || event.altKey || event.ctrlKey === event.metaKey) return
  const key = event.keyCode || event.key.toLowerCase()
  if (event.shiftKey && (key === 80 || key === 'p')) return OPEN_FEATURE_SEARCH
  if (!event.shiftKey && (key === 220 || key === '\\')) return TOGGLE_SHORTCUT_PANEL
}
