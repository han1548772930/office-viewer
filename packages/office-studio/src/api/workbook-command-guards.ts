/** Local execution context is attached by identity, keeping command DTOs and
 * observer snapshots serializable. Weak ownership ends with the request. */
const guards = new WeakMap<object, () => void>()

export function bindWorkbookCommandGuard<T extends object>(params: T, assertCurrent: () => void): T {
  if (typeof assertCurrent !== 'function') throw new TypeError('工作簿命令需要有效的上下文检查。')
  guards.set(params, assertCurrent)
  return params
}

export function workbookCommandGuard(params: unknown): (() => void) | undefined {
  return params !== null && typeof params === 'object' ? guards.get(params) : undefined
}

/** Public mutations can distinguish a missing field from own undefined (for
 * example clearing sortInfo). JSON alone drops that observable distinction. */
export function workbookCommandParamsSignature(params: unknown): string {
  const visiting = new Set<object>()
  let work = 0
  const encode = (value: unknown, depth: number): unknown => {
    if (++work > 100_000 || depth > 128) throw new RangeError('工作簿命令参数超过结构预算。')
    if (value === null) return ['null']
    if (typeof value === 'undefined') return ['undefined']
    if (typeof value === 'string' || typeof value === 'boolean') return [typeof value, value]
    if (typeof value === 'number') return ['number', Object.is(value, -0) ? '-0' : String(value)]
    if (typeof value !== 'object' || visiting.has(value)) throw new TypeError('工作簿命令参数必须是无环数据。')
    visiting.add(value)
    const fields = Object.keys(value).sort().map(key => [key, encode((value as Record<string, unknown>)[key], depth + 1)])
    const result = value instanceof Date ? ['date', String(value.getTime()), fields]
      : Array.isArray(value) ? ['array', value.length, fields] : ['object', fields]
    visiting.delete(value)
    return result
  }
  return JSON.stringify(encode(params, 0))
}
