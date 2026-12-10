import { WORKSHEET_LIFECYCLE_COMMANDS } from '../../features/sheet-workbench/sheet-worksheet-lifecycle.ts'
import { SHEET_TAB_UI_COMMANDS } from '../../api/sheet-tab-ui-commands.ts'
import type { WorkbenchMenuOverride } from '../../platform/ribbon/workbench-menu-registry.ts'
import { sheetColorHex } from '../../features/sheet-workbench/sheet-colors.ts'

export interface SheetTabMenuActions {
  rename(sheetId: string): void
  copy(sheetId: string): void
  protect(sheetId: string): void
  unprotect(sheetId: string): void
  setColor(sheetId: string, color: string): boolean | void
  customColor?(sheetId: string): void
  hide(sheetId: string): void
  delete(sheetId: string): void
  show?(sheetId: string): void
  showMenu?(sheetId: string): void
  viewProtection?(sheetId: string): void
}

export interface SheetTabMenuItem {
  key: string
  id: string
  commandId: string
  label: string
  order?: number
  hidden?: boolean
  disabled?: boolean
  danger?: boolean
  icon?: string
  tooltip?: string
  activated?: boolean
  palette?: boolean
  params?: WorkbenchMenuOverride['params']
  children?: SheetTabMenuItem[]
}

export interface SheetTabMenuOptions {
  hiddenSheets?: readonly { id: string; name: string }[]
  sheetCount?: number
  contentEditable?: boolean
  tabColor?: string
  getMenuConfig?(id: string, commandId?: string): WorkbenchMenuOverride | undefined
  commandDisabled?(commandId: string): boolean
  canExecute?(): boolean
  dispatch?(commandId: string, params: unknown): void
}

/** Public source IDs remain configurable while commands use the existing API. */
export const SHEET_TAB_MENU_IDS = {
  remove: SHEET_TAB_UI_COMMANDS.removeConfirm, copy: 'sheet.command.copy-sheet', rename: SHEET_TAB_UI_COMMANDS.rename,
  tabColor: WORKSHEET_LIFECYCLE_COMMANDS.tabColor, hide: 'sheet.command.set-worksheet-hide',
  show: SHEET_TAB_UI_COMMANDS.showMenu, protect: SHEET_TAB_UI_COMMANDS.protect, unprotect: SHEET_TAB_UI_COMMANDS.unprotect,
  changeProtection: SHEET_TAB_UI_COMMANDS.changeProtection, viewProtection: SHEET_TAB_UI_COMMANDS.viewProtection,
} as const

export function createSheetTabMenu(
  sheetId: string,
  visibleSheetCount: number,
  isProtected: boolean,
  translate: (key: string, fallback: string) => string,
  actions: SheetTabMenuActions,
  structureEditable = true,
  options: SheetTabMenuOptions = {},
) {
  const entry = (key: string, id: string, commandId: string, label: string, extra: Partial<SheetTabMenuItem> = {}): SheetTabMenuItem =>
    ({ key, id, commandId, label, ...extra })
  const color = (key: string, label: string): SheetTabMenuItem => entry(key, key, WORKSHEET_LIFECYCLE_COMMANDS.tabColor, label,
    { activated: key === 'color-reset' ? !options.tabColor : key === `color:${options.tabColor}` })
  const source: SheetTabMenuItem[] = [
    entry('delete', SHEET_TAB_MENU_IDS.remove, SHEET_TAB_MENU_IDS.remove, translate('sheet.footer.delete-sheet', '删除工作表'),
      { order: 0, danger: true, disabled: !structureEditable || visibleSheetCount <= 1 }),
    entry('copy', SHEET_TAB_MENU_IDS.copy, SHEET_TAB_MENU_IDS.copy, translate('sheet.footer.copy-sheet', '复制工作表'), { order: 1, disabled: !structureEditable }),
    entry('rename', SHEET_TAB_MENU_IDS.rename, SHEET_TAB_MENU_IDS.rename, translate('sheet.footer.rename-sheet', '重命名'), { order: 2, disabled: !structureEditable }),
    entry('tab-color', SHEET_TAB_MENU_IDS.tabColor, WORKSHEET_LIFECYCLE_COMMANDS.tabColor, translate('sheet.footer.tab-color', '标签颜色'),
      { order: 3, disabled: options.contentEditable === false, children: [
        color('color-reset', translate('sheet.footer.no-color', '无颜色')),
        entry('color-picker', 'docs.editor-color-picker', WORKSHEET_LIFECYCLE_COMMANDS.tabColor,
          translate('sheet.footer.tab-color', '标签颜色'), { palette: true }),
        ...(actions.customColor ? [color('color-custom', translate('sheet.footer.custom-color', '自定义颜色…'))] : []),
      ] }),
    entry('hide', SHEET_TAB_MENU_IDS.hide, WORKSHEET_LIFECYCLE_COMMANDS.hidden, translate('sheet.footer.hide-sheet', '隐藏工作表'),
      { order: 4, disabled: !structureEditable || visibleSheetCount <= 1 }),
    ...(actions.show || actions.showMenu ? [entry('show', SHEET_TAB_MENU_IDS.show, actions.showMenu ? SHEET_TAB_MENU_IDS.show : WORKSHEET_LIFECYCLE_COMMANDS.show, translate('sheet.footer.show-sheet', '显示工作表'),
      { order: 6, disabled: !structureEditable || (actions.showMenu ? (options.sheetCount ?? visibleSheetCount) <= 1 : !options.hiddenSheets?.length),
        ...(actions.showMenu ? {} : { children: (options.hiddenSheets ?? []).map(sheet => entry(`show:${sheet.id}`, `show:${sheet.id}`, WORKSHEET_LIFECYCLE_COMMANDS.show, sheet.name)) }) })] : []),
    ...(!isProtected ? [entry('protect-sheet', SHEET_TAB_MENU_IDS.protect, SHEET_TAB_MENU_IDS.protect, translate('sheet.footer.protect-sheet', '保护工作表'), { order: 7 })] : [
      entry('unprotect-sheet', SHEET_TAB_MENU_IDS.unprotect, SHEET_TAB_MENU_IDS.unprotect, translate('sheet.footer.unprotect-sheet', '移除工作表保护'), { order: 8 }),
      entry('protect-sheet', SHEET_TAB_MENU_IDS.changeProtection, SHEET_TAB_MENU_IDS.changeProtection, translate('sheet.footer.protect-sheet', '工作表保护设置'), { order: 9 }),
    ]),
    ...(actions.viewProtection ? [entry('view-protection', SHEET_TAB_MENU_IDS.viewProtection, SHEET_TAB_MENU_IDS.viewProtection,
      translate('sheet.footer.view-protection', '查看所有保护区域'), { order: 10 })] : []),
  ]
  const configure = (item: SheetTabMenuItem, ancestorDisabled = false): SheetTabMenuItem => {
    const config = options.getMenuConfig?.(item.id, item.commandId) ?? options.getMenuConfig?.(item.key, item.commandId)
    const commandId = config?.commandId ?? item.commandId
    const disabled = ancestorDisabled || Boolean(item.disabled || config?.disabled || options.commandDisabled?.(commandId)
      || item.id !== commandId && options.commandDisabled?.(item.id))
    return { ...item, label: config?.title ?? item.label, commandId, hidden: item.hidden || config?.hidden,
      disabled, order: config?.order ?? item.order, params: config?.params ?? item.params,
      icon: config?.icon ?? item.icon, tooltip: config?.tooltip ?? item.tooltip, activated: config?.activated ?? item.activated,
      ...(item.children ? { children: ordered(item.children.map(child => configure(child, disabled))) } : {}) }
  }
  const ordered = (items: SheetTabMenuItem[]) => items.filter(item => !item.hidden)
    .map((item, index) => ({ item, index })).sort((a, b) => (a.item.order ?? 0) - (b.item.order ?? 0) || a.index - b.index).map(({ item }) => item)
  const items = ordered(source.map(item => configure(item)))
  const find = (entries: readonly SheetTabMenuItem[], key: string): SheetTabMenuItem | undefined => {
    for (const item of entries) { if (item.key === key) return item; const child = item.children && find(item.children, key); if (child) return child }
  }
  function onColorSelect(value: unknown): boolean | void {
    const root = find(items, 'tab-color'), picker = find(items, 'color-picker'), color = sheetColorHex(value)
    if (!root || !picker || root.disabled || picker.disabled || !color || options.canExecute?.() === false
      || options.commandDisabled?.(WORKSHEET_LIFECYCLE_COMMANDS.tabColor) || options.commandDisabled?.(root.commandId)
      || options.commandDisabled?.(picker.commandId)) return false
    const item = picker.commandId !== WORKSHEET_LIFECYCLE_COMMANDS.tabColor || picker.params !== undefined ? picker : root
    if (item.commandId !== WORKSHEET_LIFECYCLE_COMMANDS.tabColor || item.params !== undefined) {
      const configured = typeof item.params === 'function' ? item.params() : item.params
      if (options.canExecute?.() === false || options.commandDisabled?.(WORKSHEET_LIFECYCLE_COMMANDS.tabColor)) return false
      options.dispatch?.(item.commandId, { subUnitId: sheetId, color, ...(configured ?? {}) })
    } else return actions.setColor(sheetId, color)
  }
  return { items, onColorSelect,
    onClick: ({ key }: { key: string | number }) => {
      // Preserve accepted private swatch-key callers; the UI now uses the full picker.
      if (typeof key === 'string' && key.startsWith('color:#')) { onColorSelect(key.slice('color:'.length)); return }
      const item = find(items, String(key)), original = find(source, String(key))
      if (!item || item.disabled || item.hidden || item.palette || item.children?.length || options.canExecute?.() === false) return
      if (item.commandId !== original?.commandId || item.params !== undefined) {
        const configured = typeof item.params === 'function' ? item.params() : item.params
        if (options.canExecute?.() === false) return
        options.dispatch?.(item.commandId, { subUnitId: sheetId, ...(configured ?? {}) })
        return
      }
      if (key === 'rename' && structureEditable) actions.rename(sheetId)
      if (key === 'copy' && structureEditable) actions.copy(sheetId)
      if (key === 'protect-sheet') actions.protect(sheetId)
      if (key === 'unprotect-sheet' && isProtected) actions.unprotect(sheetId)
      if (key === 'color-reset') actions.setColor(sheetId, '')
      if (key === 'color-custom') actions.customColor?.(sheetId)
      if (key === 'hide' && structureEditable && visibleSheetCount > 1) actions.hide(sheetId)
      if (key === 'delete' && structureEditable && visibleSheetCount > 1) actions.delete(sheetId)
      if (key === 'show' && structureEditable) actions.showMenu?.(sheetId)
      if (typeof key === 'string' && key.startsWith('show:') && structureEditable) {
        const id = key.slice('show:'.length)
        if (options.hiddenSheets?.some(sheet => sheet.id === id)) actions.show?.(id)
      }
      if (key === 'view-protection') actions.viewProtection?.(sheetId)
    },
  }
}
