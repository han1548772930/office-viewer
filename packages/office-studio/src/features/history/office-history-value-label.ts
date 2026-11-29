import type { SyncValue } from '../collaboration/office-server-protocol'

/** History values can contain whole removed containers. Summarizing them is
 * bounded independently of the server's JSON and diff budgets. */
export function officeHistoryValueLabel(value: SyncValue | undefined, maximum = 600): string {
  if (!Number.isSafeInteger(maximum) || maximum < 1 || maximum > 65_536) throw new RangeError('历史值摘要长度无效。')
  let result = '', nodes = 0, truncated = false
  const append = (text: string): void => {
    const remaining = maximum - result.length
    if (text.length <= remaining) { result += text; return }
    let end = remaining
    if (end > 0 && /[\ud800-\udbff]/u.test(text[end - 1] ?? '') && /[\udc00-\udfff]/u.test(text[end] ?? '')) end--
    result += text.slice(0, end); truncated = true
  }
  const visit = (item: SyncValue | undefined, depth: number): void => {
    if (result.length >= maximum) { truncated = true; return }
    if (++nodes > 128 || depth > 16) { append('…'); return }
    if (item === undefined) { append('—'); return }
    if (item === null) { append('空值'); return }
    if (typeof item === 'string') { append(item || '空文本'); return }
    if (typeof item === 'number' || typeof item === 'boolean') { append(String(item)); return }
    if (Array.isArray(item)) {
      for (let index = 0; index < Math.min(item.length, 12); index++) {
        if (index) append('，')
        visit(item[index], depth + 1)
        if (truncated || nodes > 128) break
      }
      if (item.length > 12) append(`…（共 ${item.length} 项）`)
      else if (!item.length) append('空列表')
      return
    }
    for (const key of ['name', 'title', 'text', 'display', 'body', 'runs', 'blocks']) {
      if (Object.hasOwn(item, key) && item[key] !== undefined) { visit(item[key], depth + 1); return }
    }
    append(`对象（${Object.keys(item).length} 项属性）`)
  }
  visit(value, 0)
  if (truncated) {
    let end = Math.min(result.length, maximum - 1)
    if (end > 0 && /[\ud800-\udbff]/u.test(result[end - 1] ?? '') && /[\udc00-\udfff]/u.test(result[end] ?? '')) end--
    result = result.slice(0, end) + '…'
  }
  return result
}
