import { h, type Component } from 'vue'
import { ClipboardPaste, Copy, RotateCcw, RotateCw, Scissors } from 'lucide-vue-next'
import { PDF_WORKBENCH_ACTIONS as actions } from '../../features/pdf/pdf-workbench-actions.ts'
import type { MenuItemType } from 'antdv-next'
import { ribbonInvocation, visibleRibbonItems, type RibbonGroup, type RibbonItem } from '../../platform/ribbon/ribbon-schema.ts'

type ContextEntry = RibbonItem & { contextValue?: string | number }
export function pdfContextInvocation(item: ContextEntry) {
  return ribbonInvocation(item, item.contextValue)
}

// Resolve the original invocation, never infer a command from a menu label or
// its current position. A disabled ancestor also disables every descendant.
export function pdfContextExtensions(entries: readonly RibbonItem[], prefix = 'pdf-extension') {
  const commands = new Map<string, ContextEntry>()
  const build = (items: readonly RibbonItem[], prefix: string, blocked: boolean): MenuItemType[] =>
    visibleRibbonItems(items).map((item, index) => {
      const key = `${prefix}-${index}`
      if (item.separator) return { type: 'divider', key }
      const disabled = blocked || !!item.disabled
      if (item.type === 'select') {
        const children = (item.options ?? []).map((option, position) => {
          const child = `${key}-value-${position}`
          const unavailable = disabled || !!option.disabled || !(option.commandId ?? item.commandId)
          if (!unavailable) commands.set(child, { ...item, contextValue: option.value })
          return { key: child, label: option.label, disabled: unavailable }
        })
        return { key, label: item.title, disabled: disabled || !children.length, children }
      }
      if (item.children?.length) {
        const children = build(item.children, key, disabled)
        if (item.type === 'split' && item.commandId) {
          const primary = `${key}-primary`
          if (!disabled) commands.set(primary, item)
          children.unshift({ key: primary, label: item.title, disabled })
        }
        return { key, label: item.title, disabled, children }
      }
      const unavailable = disabled || !item.commandId || item.type === 'menu'
      if (!unavailable) commands.set(key, item)
      return { key, label: item.title, disabled: unavailable, icon: item.icon ? h(item.icon, { size: 16, 'aria-hidden': true }) : undefined }
    })
  return { actions: commands, items: build(entries, prefix, false) }
}

export function pdfContextGroups(groups: readonly RibbonGroup[]) {
  const actions = new Map<string, ContextEntry>()
  const slots = { quick: [] as MenuItemType[], format: [] as MenuItemType[], layout: [] as MenuItemType[], others: [] as MenuItemType[] }
  for (const [index, group] of groups.entries()) {
    if (group.hidden) continue
    const slot = group.id === 'contextMenu.quick' ? 'quick' : group.id === 'contextMenu.format' ? 'format'
      : group.id === 'contextMenu.layout' ? 'layout' : 'others'
    const extension = pdfContextExtensions(group.items, `pdf-extension-${index}-${group.id}`)
    for (const [key, item] of extension.actions) actions.set(key, item)
    slots[slot].push(...extension.items)
  }
  return { actions, ...slots, available: Object.values(slots).some(items => items.length > 0) }
}

const quickIcons = new Map<string, Component>([
  ['copy', Copy], ['pdf.context.copy-object', Copy], ['pdf.context.cut-object', Scissors], ['paste-object', ClipboardPaste],
  [actions.copyPage, Copy], [actions.rotateLeft, RotateCcw], [actions.rotateRight, RotateCw],
])

/** Keep the antdv-next MenuItem keyboard and disabled behavior in the three-column header. */
export function pdfQuickTiles(items: readonly MenuItemType[]): MenuItemType[] {
  return items.map(item => {
    if (!item || item.type === 'divider' || item.type === 'group' || 'children' in item) return item
    const Icon = quickIcons.get(String(item.key))
    return { ...item, class: 'pdf-quick-tile', icon: item.icon ?? (Icon ? h(Icon, { size: 16, 'aria-hidden': true }) : undefined) }
  })
}
