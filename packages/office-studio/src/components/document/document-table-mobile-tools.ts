import type { RibbonItem } from '../../platform/ribbon/ribbon-schema'

// Position is local to the compact menu. Orders from separate desktop groups
// collide when the shared menu adapter sorts its input.
const layoutOrder = ['doc-table-insert', 'doc-table-delete', 'doc-table-merge', 'doc-table-unmerge', 'doc-table-title', 'doc-table-header']
export function documentTableMobileActions(items: readonly RibbonItem[]) {
  return layoutOrder.flatMap((id, order) => {
    const item = items.find(entry => entry.id === id && !entry.hidden)
    return item ? [{ ...item, order }] : []
  })
}

export type TableDrawerSnap = 'compact' | 'expanded'
export function tableDrawerPercent(snap: TableDrawerSnap, changeY = 0, height = 1) {
  const origin = snap === 'compact' ? 40 : 80
  return Math.min(80, Math.max(0, origin - changeY * 100 / Math.max(1, height)))
}
export function tableDrawerRelease(snap: TableDrawerSnap, changeY: number, duration: number, percent: number): TableDrawerSnap | 'closed' {
  if (percent < 20 || changeY > 48 && (snap === 'compact' || changeY / Math.max(1, duration) > 0.55)) return 'closed'
  if (snap === 'compact' && changeY < -24) return 'expanded'
  if (snap === 'expanded' && changeY > 24) return 'compact'
  return percent < 60 ? 'compact' : 'expanded'
}
