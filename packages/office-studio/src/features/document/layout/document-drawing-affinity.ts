/** Layout keys end with a flat JSON tuple. Both author IDs and strings in the
 * tuple can contain a colon followed by an apparent tuple opener. */
function drawingAddress(key: string) {
  const bitmap = key.startsWith('image:')
  for (let start = key.lastIndexOf('['); start >= 0; start = start ? key.lastIndexOf('[', start - 1) : -1) {
    if (start && key[start - 1] !== ':') continue
    let tuple: unknown
    try { tuple = JSON.parse(key.slice(start)) } catch { continue }
    if (!Array.isArray(tuple) || tuple.length !== (bitmap ? 10 : 11)) continue
    const [page, host, section, column, cell, repeated, row, fragment, offset, x, y] = tuple
    if (!Number.isSafeInteger(page) || page < 0 || typeof repeated !== 'boolean'
      || !bitmap && (!Number.isSafeInteger(offset) || !Number.isFinite(x) || !Number.isFinite(y))) return
    const prefix = key.slice(0, start)
    // The bitmap suffix contains section, table and both UTF-16 offsets.
    const stable = JSON.stringify([prefix, page, host, section, cell, repeated, ...(bitmap ? tuple.slice(6) : [offset])])
    const slot = bitmap ? undefined : JSON.stringify([prefix, page, host, section, column, row, fragment, offset])
    return { bitmap, stable, slot, cell, column, row, fragment, x, y }
  }
}

type Address = NonNullable<ReturnType<typeof drawingAddress>>
function sameFlow(a: Address, b: Address) {
  return !a.bitmap && a.stable === b.stable && a.column === b.column && a.row === b.row && a.fragment === b.fragment
}

export function sameDocumentDrawingFlowAddress(left?: string, right?: string): boolean {
  const a = left && drawingAddress(left), b = right && drawingAddress(right)
  return !!a && !!b && sameFlow(a, b)
}

/** Editing only. Print and export keep their captured physical keys. Group
 * children can repeat the primary's key, so count distinct addresses. */
export function documentDrawingReflowKey(keys: Iterable<string>, preferred?: string): string | undefined {
  if (!preferred) return
  const addresses = new Set(keys)
  if (addresses.has(preferred)) return preferred
  const old = drawingAddress(preferred)
  if (!old) return
  let reassigned = false
  const flow: string[] = [], candidates: string[] = []
  const column = new Set<string>(), row = new Set<string>(), origin = new Set<string>()
  for (const key of addresses) {
    const next = drawingAddress(key)
    if (!next) continue
    if (next.stable !== old.stable) {
      // A different cell or header role now owns the captured flow slot.
      // The only remaining copy of the old cell could be its neighbour.
      if (old.slot && next.slot === old.slot) reassigned = true
      continue
    }
    if (sameFlow(old, next)) flow.push(key)
    if (typeof old.cell !== 'string' || !old.cell) continue
    candidates.push(key)
    if (old.bitmap) continue
    if (old.column != null && next.column === old.column) column.add(key)
    if (old.row != null && next.row === old.row) row.add(key)
    if (old.x === next.x && old.y === next.y) origin.add(key)
  }
  if (flow.length) return flow.length === 1 ? flow[0] : undefined
  if (reassigned) return
  const matches = candidates.filter(key => [column, row, origin].every(group => !group.size || group.has(key)))
  return matches.length === 1 ? matches[0] : undefined
}

/** A captured instance is an editing constraint. Do not select a neighbour
 * when the expected copy disappears or two physical owners have the same key. */
export function documentDrawingEditInstance<T extends { page: number; key?: string }>(items: readonly T[],
  preferred: { page: number; key?: string }): T | undefined {
  const page = items.filter(item => item.page === preferred.page)
  if (preferred.key === undefined) return page.length === 1 ? page[0] : undefined
  const key = documentDrawingReflowKey(page.flatMap(item => item.key ? [item.key] : []), preferred.key)
  if (!key) return
  const matches = page.filter(item => item.key === key)
  return matches.length === 1 ? matches[0] : undefined
}
