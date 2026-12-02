/** A parent-owned, confirmed copy that can be opened without a live service. */
export interface OfficeEmbeddedSnapshot {
  revision: number
  model: Record<string, unknown> & { id: string; kind: 'workbook' | 'document' }
}

export const OFFICE_EMBEDDED_SNAPSHOT_BYTES = 16 * 1024 * 1024

function object(value: unknown): value is Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value)
}

/** Validate the portable JSON boundary before it reaches an editor normalizer. */
export function readOfficeEmbeddedSnapshot(value: unknown, childId: string): OfficeEmbeddedSnapshot | undefined {
  if (!object(value) || typeof value.revision !== 'number' || !Number.isSafeInteger(value.revision) || value.revision < 0) return
  const model = value.model
  if (!object(model) || model.id !== childId || model.kind !== 'workbook' && model.kind !== 'document') return
  if (model.kind === 'workbook' ? !Array.isArray(model.sheets) : !Array.isArray(model.blocks) || !object(model.page)) return
  const pending: Array<{ value: unknown; depth: number }> = [{ value: model, depth: 0 }]
  const seen = new Set<object>()
  const encoder = new TextEncoder()
  let nodes = 0, bytes = 0
  while (pending.length) {
    const entry = pending.pop()!
    if (++nodes > 2_000_000 || entry.depth > 64) return
    if (entry.value === null || typeof entry.value === 'boolean') continue
    if (typeof entry.value === 'number') { if (!Number.isFinite(entry.value)) return; continue }
    if (typeof entry.value === 'string') bytes += encoder.encode(entry.value).byteLength
    else if (typeof entry.value === 'object') {
      if (seen.has(entry.value)) return
      seen.add(entry.value)
      if (!Array.isArray(entry.value) && Object.getPrototypeOf(entry.value) !== Object.prototype && Object.getPrototypeOf(entry.value) !== null) return
      for (const [field, child] of Object.entries(entry.value)) {
        if (['__proto__', 'constructor', 'prototype'].includes(field)) return
        bytes += encoder.encode(field).byteLength
        pending.push({ value: child, depth: entry.depth + 1 })
      }
    } else return
    if (bytes > OFFICE_EMBEDDED_SNAPSHOT_BYTES) return
  }
  if (encoder.encode(JSON.stringify(model)).byteLength > OFFICE_EMBEDDED_SNAPSHOT_BYTES) return
  return { revision: value.revision, model: { ...model, id: childId, kind: model.kind } }
}
