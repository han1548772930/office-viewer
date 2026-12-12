/** Native field locks govern cached-result refresh; SDT content locks are separate. */
export interface DocumentRefreshField {
  dirty?: boolean
  locked?: boolean
  containsNestedFields?: boolean
  metadata?: Record<string, unknown>
}

const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)

/** For native round trips, preserve the difference between absent and explicitly clean. */
export function documentFieldCacheState(field: DocumentRefreshField): { dirty?: boolean } {
  const source = field.metadata?.source
  const properties = record(source) && record(source.properties) ? source.properties : undefined
  const dirty = field.dirty !== undefined ? field.dirty
    : record(source) && source.dirty !== undefined ? source.dirty : properties?.dirty
  if (dirty === undefined) return {}
  if (typeof dirty !== 'boolean') throw new TypeError('原生字段缓存状态必须为布尔值。')
  return { dirty }
}

export function documentFieldNativeFlag(field: DocumentRefreshField, key: 'locked' | 'containsNestedFields'): boolean {
  // Explicit author changes supersede immutable import provenance.
  if (field[key] !== undefined) return field[key] === true
  const source = field.metadata?.source
  const properties = record(source) && record(source.properties) ? source.properties : undefined
  const value = record(source) ? source[key] ?? properties?.[key] : undefined
  return value === true || value === 1 || value === '1' || value === 'true'
}

export function documentFieldRetainsNestedFields(field: DocumentRefreshField): boolean {
  const source = field.metadata?.source
  // These ranges are relative to the native cache. Clearing an optional flag
  // cannot make them safe after replacing that cache.
  return record(source) && Array.isArray(source.nestedFields) && source.nestedFields.length > 0
}

export function documentFieldLocked(field: DocumentRefreshField): boolean {
  return documentFieldNativeFlag(field, 'locked')
}

export function documentFieldAutomaticRefreshBlocked(field: DocumentRefreshField): boolean {
  return documentFieldLocked(field) || documentFieldNativeFlag(field, 'containsNestedFields') || documentFieldRetainsNestedFields(field)
}
