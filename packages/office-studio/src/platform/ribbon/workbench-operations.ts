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
  bind: (run: WorkbenchUiOperationHandler) => Disposable
  execute: WorkbenchUiOperationHandler
}

export function isWorkbenchUiOperation(id: string): id is WorkbenchUiOperation {
  return id === OPEN_FEATURE_SEARCH || id === TOGGLE_SHORTCUT_PANEL || id === OPEN_OFFICE_SIGNATURES
}

export function workbenchUiShortcut(event: KeyboardEvent): WorkbenchUiOperation | undefined {
  if (event.defaultPrevented || event.repeat || event.isComposing || event.keyCode === 229
    || event.altKey || !(event.ctrlKey || event.metaKey)) return
  if (event.shiftKey && (event.code === 'KeyP' || event.key.toLowerCase() === 'p')) return OPEN_FEATURE_SEARCH
  if (!event.shiftKey && (event.code === 'Backslash' || event.key === '\\')) return TOGGLE_SHORTCUT_PANEL
}
