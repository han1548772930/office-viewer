import type { MenuItemType } from 'antdv-next'
import { visibleRibbonItems, type RibbonItem } from '../../platform/ribbon/ribbon-schema.ts'

// Resolve the original invocation, never infer a command from a menu label or
// its current position. A disabled ancestor also disables every descendant.
export function pdfContextExtensions(entries: readonly RibbonItem[]) {
  const commands = new Map<string, RibbonItem>()
  const build = (items: readonly RibbonItem[], prefix: string, blocked: boolean): MenuItemType[] =>
    visibleRibbonItems(items).map((item, index) => {
      const key = `${prefix}-${index}`
      if (item.separator) return { type: 'divider', key }
      const disabled = blocked || !!item.disabled
      if (item.children?.length) return { key, label: item.title, disabled, children: build(item.children, key, disabled) }
      if (!disabled) commands.set(key, item)
      return { key, label: item.title, disabled }
    })
  return { actions: commands, items: build(entries, 'pdf-extension', false) }
}
