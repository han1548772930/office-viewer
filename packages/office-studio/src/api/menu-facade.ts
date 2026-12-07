import type { OfficeStudio } from './office-studio'
import type { Disposable } from './events'
import { workbenchMenuRegistryFor, type WorkbenchMenuItem } from '../platform/ribbon/workbench-menu-registry'

export interface IFacadeSubmenuItem extends Omit<WorkbenchMenuItem, 'action' | 'groups'> {}
export interface IFacadeMenuItem extends IFacadeSubmenuItem { action: string | (() => void) }
const RibbonPosition = Object.freeze({ START: 'ribbon.start', INSERT: 'ribbon.insert', FORMULAS: 'ribbon.formulas', DATA: 'ribbon.data', VIEW: 'ribbon.view', OTHERS: 'ribbon.others' })
const RibbonStartGroup = Object.freeze({ HISTORY: 'ribbon.start.history', FORMAT: 'ribbon.start.format', LAYOUT: 'ribbon.start.layout', NUMBER: 'ribbon.start.number', OTHERS: 'ribbon.start.others' })
const MenuManagerPosition = Object.freeze({ RIBBON: 'ribbon', CONTEXT_MENU: 'contextMenu' })

function itemInput<T extends IFacadeSubmenuItem>(item: T): T {
  if (!item || typeof item !== 'object' || typeof item.id !== 'string' || !item.id.trim() || typeof item.title !== 'string'
    || item.order !== undefined && !Number.isFinite(item.order)) throw new TypeError('菜单条目无效。')
  return { ...item, ...(item.gridLayout ? { gridLayout: { ...item.gridLayout } } : {}) }
}
abstract class FMenuBase implements Disposable {
  private readonly mounts = new Set<Disposable>()
  private disposed = false
  protected readonly api: OfficeStudio
  constructor(api: OfficeStudio) {
    this.api = api
  }
  abstract __getSchema(): WorkbenchMenuItem
  appendTo(path: string | string[]): Disposable {
    if (this.disposed) throw new Error('菜单已释放。')
    const mount = workbenchMenuRegistryFor(this.api).append(path, this.__getSchema()); this.mounts.add(mount)
    return { dispose: () => { mount.dispose(); this.mounts.delete(mount) } }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true
    for (const mount of this.mounts) mount.dispose(); this.mounts.clear() }
  /** @internal Nested builders cannot cross editor owners. */
  belongsTo(api: OfficeStudio): boolean { return this.api === api }
}
export class FMenu extends FMenuBase {
  static RibbonStartGroup = RibbonStartGroup
  static RibbonPosition = RibbonPosition
  static MenuManagerPosition = MenuManagerPosition
  private readonly item: IFacadeMenuItem
  constructor(api: OfficeStudio, item: IFacadeMenuItem) {
    super(api); this.item = itemInput(item)
    if (typeof item.action !== 'function' && (typeof item.action !== 'string' || !item.action.trim())) throw new TypeError('菜单必须指定命令或回调。')
  }
  __getSchema(): WorkbenchMenuItem { return { ...this.item } }
}
export class FSubmenu extends FMenuBase {
  private readonly item: IFacadeSubmenuItem
  private readonly groups: Array<Array<FMenu | FSubmenu>> = [[]]
  constructor(api: OfficeStudio, item: IFacadeSubmenuItem) { super(api); this.item = itemInput(item) }
  addSubmenu(menu: FMenu | FSubmenu): this {
    if (!(menu instanceof FMenu || menu instanceof FSubmenu) || !menu.belongsTo(this.api) || menu === this) throw new TypeError('子菜单必须属于同一工作台且不能引用自身。')
    // Resolve now to reject indirect cycles before appending to a live registry.
    if (menu instanceof FSubmenu && menu.contains(this)) throw new TypeError('子菜单不能形成循环。')
    this.groups.at(-1)!.push(menu); return this
  }
  private contains(menu: FSubmenu): boolean { return this.groups.some(group => group.some(item => item === menu || item instanceof FSubmenu && item.contains(menu))) }
  addSeparator(): this { this.groups.push([]); return this }
  __getSchema(): WorkbenchMenuItem { return { ...this.item, groups: this.groups.map(group => group.map(item => item.__getSchema())) } }
}
