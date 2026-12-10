import { computed, h, nextTick, onUnmounted, shallowRef, watch } from 'vue'
import type { MenuItemType } from 'antdv-next'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { bindWorkbookCommandGuard } from '../../api/workbook-command-guards.ts'
import { SHEET_TAB_UI_COMMANDS, type SheetTabUiCommandId, type SheetTabUiInput } from '../../api/sheet-tab-ui-commands.ts'
import { createSheetTabMenu } from '../../components/spreadsheet/sheet-tab-menu.ts'
import SheetColorControl from '../../components/spreadsheet/SheetColorControl.vue'
import type { WorkbenchMenuRegistry } from '../../platform/ribbon/workbench-menu-registry.ts'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../../platform/ribbon/ribbon-command-menu.ts'
import { sameSheetTabContext, sameSheetTabHost, snapshotSheetTabContext, type SheetTabContext } from './sheet-tab-navigation.ts'
import type { WorksheetLifecycleCommandInput } from './sheet-worksheet-lifecycle.ts'

export interface SheetTabActionRequest {
  requestId: number
  sheetId: string
  name: string
  owner: SheetTabContext
  root: HTMLElement
  anchor: HTMLElement
}
interface SheetTabActionsOptions {
  root(): HTMLElement | null
  context(): SheetTabContext
  sheets(): readonly ExcelSheetView[]
  structureEditable(): boolean
  contentEditable(): boolean
  blocked(): boolean
  commandDisabled(commandId: string, sheetId: string): boolean
  registry(): WorkbenchMenuRegistry | undefined
  editorOwner(): string | undefined
  translate(key: string, fallback: string): string
  rename(id: string, name: string, context: WorksheetLifecycleCommandInput, complete: (applied: boolean) => void): void
  remove(id: string, context: WorksheetLifecycleCommandInput, complete: (applied: boolean) => void): void
  copy(id: string, context: WorksheetLifecycleCommandInput): void
  hide(id: string, context: WorksheetLifecycleCommandInput): void
  show(id: string, context: WorksheetLifecycleCommandInput): void
  color(id: string, value: string, context: WorksheetLifecycleCommandInput, complete?: (applied: boolean) => void): void
  customColor(id: string): void
  protect(id: string): void
  unprotect(id: string): void
  viewProtection(id: string): void
  command(id: string, params: unknown): void
  uiCommand?(id: SheetTabUiCommandId, input: SheetTabUiInput): boolean
  showMenu(): boolean
}

/** Tab menus and drafts retain the host that opened them, including its DOM. */
export function useSheetTabActions(options: SheetTabActionsOptions) {
  const menuRequest = shallowRef<SheetTabActionRequest>(), renameRequest = shallowRef<SheetTabActionRequest>(),
    deleteRequest = shallowRef<SheetTabActionRequest>()
  let alive = true, generation = 0, focusGeneration = 0, publishing = false
  const current = (request: SheetTabActionRequest): boolean => alive && !options.blocked()
    && request.root === options.root() && request.root.isConnected && request.anchor.isConnected && request.root.contains(request.anchor)
    && options.sheets().some(sheet => sheet.id === request.sheetId && sheet.visible !== false)
    && sameSheetTabContext(request.owner, options.context())
  function capture(sheetId: string): SheetTabActionRequest | undefined {
    const root = options.root(), sheet = options.sheets().find(sheet => sheet.id === sheetId && sheet.visible !== false)
    const anchor = root && [...root.querySelectorAll<HTMLElement>('.sheet-tab-slot')].find(element => element.dataset.sheetId === sheetId)
    const owner = snapshotSheetTabContext(options.context())
    if (!alive || options.blocked() || !root?.isConnected || !anchor?.isConnected || !sheet || owner.activeSheetId !== sheetId) return
    return { requestId: ++generation, sheetId, name: sheet.name, root, anchor, owner }
  }
  function context(request: SheetTabActionRequest): WorksheetLifecycleCommandInput {
    return bindWorkbookCommandGuard({ unitId: request.owner.workbookId, expectedRevision: request.owner.revision,
      expectedHistoryGeneration: request.owner.historyGeneration,
      ...(request.owner.workbookId ? { host: { unitId: request.owner.workbookId, sheetId: request.owner.activeSheetId } } : {}) }, () => {
      if (!current(request)) throw new Error('工作表操作的页签、宿主、用户或内容已更改。')
    })
  }
  function focus(request: SheetTabActionRequest): void {
    const owner = snapshotSheetTabContext(options.context()), origin = request.root.ownerDocument.activeElement, ticket = ++focusGeneration
    if (!sameSheetTabHost(request.owner, owner)) return
    void nextTick(() => {
      if (!alive || ticket !== focusGeneration || menuRequest.value || renameRequest.value || deleteRequest.value
        || options.blocked() || request.root !== options.root() || !request.root.isConnected
        || !sameSheetTabContext(owner, options.context())) return
      const document = request.root.ownerDocument, active = document.activeElement
      if (active && active !== document.body && active !== document.documentElement && active !== origin && !request.root.contains(active)) return
      request.root.querySelector<HTMLButtonElement>('[role="tab"][aria-selected="true"]')?.focus({ preventScroll: true })
    })
  }
  function closeMenu(restore = false) {
    const request = menuRequest.value
    menuRequest.value = undefined
    if (restore && request && current(request)) focus(request)
  }
  function openMenu(sheetId: string) {
    if (renameRequest.value || deleteRequest.value) return
    focusGeneration++
    menuRequest.value = capture(sheetId)
  }
  function startRename(sheetId: string) {
    if (!options.structureEditable() || options.commandDisabled('sheet.command.set-worksheet-name', sheetId) || deleteRequest.value) return false
    const request = capture(sheetId)
    if (!request) return false
    closeMenu(); focusGeneration++; renameRequest.value = request
    return true
  }
  function startDelete(sheetId: string) {
    if (!options.structureEditable() || options.commandDisabled('sheet.command.remove-sheet', sheetId) || renameRequest.value) return false
    const request = capture(sheetId)
    if (!request) return false
    closeMenu(); focusGeneration++; deleteRequest.value = request
    return true
  }
  function requestRename(sheetId: string) {
    const request = capture(sheetId)
    if (!request) return false
    if (!options.uiCommand) return startRename(sheetId)
    const input = context(request)
    return options.uiCommand(SHEET_TAB_UI_COMMANDS.rename, bindWorkbookCommandGuard({ ...input, subUnitId: sheetId }, () => {
      if (!current(request)) throw new Error('重命名入口的工作台或内容已更改。')
    }))
  }
  function cancelRename(requestId: number) {
    const request = renameRequest.value
    if (request?.requestId !== requestId) return
    renameRequest.value = undefined
    if (current(request)) focus(request)
  }
  function confirmRename(name: string, requestId: number, restoreFocus: boolean) {
    const request = renameRequest.value
    if (request?.requestId !== requestId || publishing) return
    if (!current(request) || !options.structureEditable() || options.commandDisabled('sheet.command.set-worksheet-name', request.sheetId)) {
      renameRequest.value = undefined; return
    }
    let applied = name === request.name
    publishing = true
    try { if (!applied) options.rename(request.sheetId, name, context(request), result => { applied = result }) }
    finally { publishing = false }
    if (renameRequest.value !== request) return
    if (!applied && current(request)) return
    renameRequest.value = undefined
    if (restoreFocus && applied) focus(request)
  }
  function confirmDelete(requestId: number) {
    const request = deleteRequest.value
    if (request?.requestId !== requestId || publishing) return
    if (!current(request) || !options.structureEditable() || options.commandDisabled('sheet.command.remove-sheet', request.sheetId)) {
      deleteRequest.value = undefined; return
    }
    let applied = false
    publishing = true
    try { options.remove(request.sheetId, context(request), result => { applied = result }) }
    finally { publishing = false }
    if (deleteRequest.value === request && (applied || !current(request))) deleteRequest.value = undefined
  }
  function cancelDelete(requestId: number) {
    const request = deleteRequest.value
    if (request?.requestId !== requestId) return
    deleteRequest.value = undefined
    if (current(request)) focus(request)
  }
  const menu = computed(() => {
    const request = menuRequest.value, registry = options.registry()
    if (!request) return { items: [] as MenuItemType[], selectedKeys: [] as string[], onClick: (_event: { key: string | number }) => {} }
    const act = (run: () => void) => { if (menuRequest.value !== request || !current(request)) return; closeMenu(); run() }
    const ui = (commandId: SheetTabUiCommandId, sheetId: string, fallback: () => void) => act(() => {
      if (options.uiCommand) {
        const input = context(request)
        options.uiCommand(commandId, bindWorkbookCommandGuard({ ...input, subUnitId: sheetId }, () => {
          if (!current(request)) throw new Error('页签入口的工作台或内容已更改。')
        }))
      } else fallback()
    })
    const source = createSheetTabMenu(request.sheetId, options.sheets().filter(sheet => sheet.visible !== false).length,
      Boolean(options.sheets().find(sheet => sheet.id === request.sheetId)?.worksheetProtection), options.translate, {
        rename: id => ui(SHEET_TAB_UI_COMMANDS.rename, id, () => { startRename(id) }), copy: id => act(() => options.copy(id, context(request))),
        hide: id => act(() => options.hide(id, context(request))), show: id => act(() => options.show(id, context(request))),
        setColor: (id, value) => {
          if (menuRequest.value !== request || !current(request)) return false
          let applied: boolean | undefined
          const input = context(request)
          options.color(id, value, bindWorkbookCommandGuard({ ...input }, () => {
            if (menuRequest.value !== request || !current(request)) throw new Error('标签颜色菜单的宿主或内容已更改。')
          }), result => { applied = result })
          if (applied !== false && menuRequest.value === request) closeMenu()
          return applied
        },
        customColor: id => act(() => options.customColor(id)),
        protect: id => ui(options.sheets().find(sheet => sheet.id === id)?.worksheetProtection ? SHEET_TAB_UI_COMMANDS.changeProtection : SHEET_TAB_UI_COMMANDS.protect, id, () => options.protect(id)),
        unprotect: id => ui(SHEET_TAB_UI_COMMANDS.unprotect, id, () => options.unprotect(id)),
        viewProtection: id => ui(SHEET_TAB_UI_COMMANDS.viewProtection, id, () => options.viewProtection(id)),
        showMenu: id => ui(SHEET_TAB_UI_COMMANDS.showMenu, id, () => { options.showMenu() }),
        delete: id => ui(SHEET_TAB_UI_COMMANDS.removeConfirm, id, () => { startDelete(id) }),
      }, options.structureEditable(), {
        hiddenSheets: options.sheets().filter(sheet => sheet.visible === false && sheet.hiddenState !== 2),
        sheetCount: options.sheets().length,
        contentEditable: options.contentEditable(), tabColor: options.sheets().find(sheet => sheet.id === request.sheetId)?.tabColor,
        getMenuConfig: (id, commandId) => registry?.getMenuConfig(id, commandId),
        commandDisabled: id => options.commandDisabled(id, request.sheetId), canExecute: () => menuRequest.value === request && current(request),
        dispatch: (id, params) => act(() => {
          const guard = context(request)
          options.command(id, bindWorkbookCommandGuard({ ...guard, ...(params as object) }, () => {
            if (!current(request)) throw new Error('工作表菜单的宿主或内容已更改。')
          }))
        }),
      })
    const extension = createRibbonMenuModel((registry?.contextGroups('contextMenu.footerTabs') ?? [])
      .filter(group => !group.hidden).flatMap(group => group.items.map(item => ({ ...item,
        disabled: item.disabled || registry?.getMenuConfig(group.id)?.disabled }))))
    const selectedKeys = [...extension.selectedKeys]
    const label = (entries: typeof source.items): MenuItemType[] => entries.map(item => {
      if (item.palette) return { key: item.key, disabled: item.disabled, class: 'sheet-tab-color-picker',
        label: h(SheetColorControl, { title: item.label, field: 'tab', inline: true, split: false,
          commandId: item.commandId, defaultColor: '#000000',
          selectedColor: options.sheets().find(sheet => sheet.id === request.sheetId)?.tabColor || undefined,
          disabled: Boolean(item.disabled), onExecute: (_id: string, value?: string, complete?: (applied: boolean) => void) => {
            const applied = menuRequest.value === request && current(request) && source.onColorSelect(value) !== false
            complete?.(applied)
          } }) }
      if (item.activated) selectedKeys.push(item.key)
      const icon = item.icon && registry?.getComponent(item.icon)
      return { key: item.key, label: h('span', { 'data-ribbon-editor-owner': options.editorOwner() }, item.label),
        disabled: item.disabled, danger: item.danger, title: item.tooltip,
        ...(icon ? { icon: h(icon, { size: 16 }) } : {}), ...(item.children ? { children: label(item.children) } : {}) }
    })
    const items = [...label(source.items), ...(extension.items.length ? [{ type: 'divider' as const }, ...extension.items] : [])]
    return { items, selectedKeys,
      onClick: (event: { key: string | number }) => {
        if (menuRequest.value !== request || !current(request)) return
        const invocation = ribbonMenuInvocation(extension, String(event.key))
        if (invocation && current(request)) act(() => {
          const params = invocation.params
          if (params && typeof params === 'object' && !Array.isArray(params)) {
            options.command(invocation.commandId, bindWorkbookCommandGuard({ ...params }, () => {
              if (!current(request)) throw new Error('工作表扩展菜单的宿主或内容已更改。')
            }))
          } else options.command(invocation.commandId, params)
        })
        else source.onClick(event)
      } }
  })
  watch(() => [options.context(), options.sheets(), options.blocked(), options.structureEditable(), options.contentEditable()], () => {
    if (publishing) return
    if (menuRequest.value && !current(menuRequest.value)) closeMenu()
    if (renameRequest.value && (!current(renameRequest.value) || !options.structureEditable())) renameRequest.value = undefined
    if (deleteRequest.value && (!current(deleteRequest.value) || !options.structureEditable())) deleteRequest.value = undefined
  }, { flush: 'sync' })
  onUnmounted(() => { alive = false; focusGeneration++; menuRequest.value = undefined; renameRequest.value = undefined; deleteRequest.value = undefined })
  return { menuRequest, renameRequest, deleteRequest, menu, current, openMenu, closeMenu, startRename, requestRename, startDelete, confirmRename, cancelRename, confirmDelete, cancelDelete }
}
