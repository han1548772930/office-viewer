import type { RibbonItem } from '../../platform/ribbon/ribbon-schema'
import type { WorkbenchMenuOverride } from '../../platform/ribbon/workbench-menu-registry'

type ContextItem = Pick<RibbonItem, 'id' | 'title' | 'hidden' | 'disabled' | 'commandId' | 'children'>

/** Project the same permission- and configuration-filtered tree for rendering, search and dispatch. */
export function documentContextItems<T extends ContextItem>(items: readonly T[],
  override: (id: string, commandId?: string) => WorkbenchMenuOverride | undefined, parentDisabled = false): T[] {
  return items.flatMap(item => {
    const config = override(item.id, item.commandId)
    if (item.hidden || config?.hidden) return []
    const disabled = parentDisabled || !!item.disabled || !!config?.disabled
    const children = item.children && documentContextItems(item.children, override, disabled)
    if (children && !children.length && !item.commandId) return []
    return [{ ...item, title: config?.title ?? item.title, disabled, ...(children ? { children } : {}) }]
  })
}
