import type { RibbonTab } from '../../platform/ribbon/ribbon-schema.ts'
import { PDF_MENU_KEYS } from '../../features/pdf/pdf-menu-keys.ts'

export function pdfRibbonMenuKeys(input: readonly RibbonTab[]): RibbonTab[] {
  return input.map(tab => ({ ...tab, menuId: PDF_MENU_KEYS.tabs[tab.id] ?? tab.menuId, groups: tab.groups.map(group => {
    const menuId = PDF_MENU_KEYS.groups[group.id]
    if (!menuId) return group
    return { ...group, menuId, items: group.items.map(item => ({ ...item, menuId: PDF_MENU_KEYS.items[item.id] ?? item.menuId })) }
  }) }))
}
