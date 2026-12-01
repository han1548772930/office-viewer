/** Command observers receive detached data, including explicit resets and
 * typed public values which are not representable by a JSON round trip. */
export function cloneCommandPayload<T>(value: T): T
export function cloneCommandPayload(value: unknown): unknown {
  if (value instanceof Date) return new Date(value.getTime())
  if (value instanceof ArrayBuffer || ArrayBuffer.isView(value)) return structuredClone(value)
  if (Array.isArray(value)) return value.map(cloneCommandPayload)
  if (value && typeof value === 'object') return Object.fromEntries(Object.entries(value).map(([key, entry]) => [key, cloneCommandPayload(entry)]))
  return value
}
