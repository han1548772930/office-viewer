/** Display text is separate from the raw member key, including the empty string. */
export function pivotChartMemberLabel(key: string) { return key || '（空白）' }
export function pivotChartMemberList(items: readonly string[], selected: readonly string[], query: string) {
  const keys = new Set(selected), needle = query.trim().toLocaleLowerCase()
  const visible = needle ? items.filter(key => pivotChartMemberLabel(key).toLocaleLowerCase().includes(needle)) : items
  let checked = 0
  for (const key of visible) if (keys.has(key)) checked++
  return { visible, keys, checked, all: checked > 0 && checked === visible.length, partial: checked > 0 && checked < visible.length }
}
export function togglePivotChartMembers(items: readonly string[], selected: readonly string[], targets: readonly string[], checked: boolean) {
  const keys = new Set(selected)
  for (const target of targets) {
    if (checked) keys.add(target)
    else keys.delete(target)
  }
  return items.filter(key => keys.has(key))
}
