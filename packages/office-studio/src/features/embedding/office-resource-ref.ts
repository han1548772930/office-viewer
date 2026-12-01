import { cloneModel } from '../../domain/serialization'
import { EmbedError, EmbedErrorCode, embedIdentity, type FUnitRef, type OfficeResourceRef, type OfficeResourceRefFile } from '../../domain/office-embed'

function record(value: unknown): value is Record<string, unknown> {
  return !!value && typeof value === 'object' && !Array.isArray(value)
}
function extension(value: unknown): value is string | readonly string[] {
  return typeof value === 'string' || Array.isArray(value) && value.every(item => typeof item === 'string')
}
/** The public resource locator is data. It never performs IO during authoring. */
export function normalizeOfficeResourceRef(input: FUnitRef): OfficeResourceRef {
  if (typeof input === 'string') {
    // The fixed 1.6.0 resources parser accepts only #unit=...&type=...;
    // structured refs carry external files, part selectors and extensions.
    if (!input.startsWith('#') || input.trim() !== input) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, input)
    const entries = new Map<string, string>()
    try {
      for (const raw of input.slice(1).split('&')) {
        const equal = raw.indexOf('=')
        if (equal <= 0) throw new TypeError('invalid resource fragment')
        const key = decodeURIComponent(raw.slice(0, equal)), value = decodeURIComponent(raw.slice(equal + 1))
        if (!value || !['unit', 'type'].includes(key) || entries.has(key)) throw new TypeError('invalid resource fragment')
        entries.set(key, value)
      }
    } catch { throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, input) }
    const selector = entries.get('unit'), type = entries.get('type')
    if (!selector || !type) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, input)
    return normalizeOfficeResourceRef({ file: { kind: 'self' }, unit: { selector, type } })
  }
  if (!record(input) || !record(input.file) || !record(input.unit)
    || !['self', 'relative', 'uri'].includes(String(input.file.kind))) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, input)
  const file = normalizeFile(input.file)
  embedIdentity(input.unit.selector, 'unit.selector')
  embedIdentity(input.unit.type, 'unit.type')
  if (input.part !== undefined && (!record(input.part) || typeof input.part.kind !== 'string' || !input.part.kind
    || Object.values(input.part).some(value => value !== undefined && !extension(value)))) throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, input.part)
  if (input.extensions !== undefined && (!record(input.extensions) || Object.values(input.extensions).some(value => !extension(value)))) {
    throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, input.extensions)
  }
  const part = input.part
  if (part?.kind === 'sheet' && (typeof part.sheetName !== 'string' || !part.sheetName)
    || part?.kind === 'range' && [part.ref, part.sheetName, part.range].some(value => typeof value !== 'string' || !value)
    || part?.kind === 'table' && (typeof part.tableName !== 'string' || !part.tableName)) {
    throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, part)
  }
  return cloneModel({ file,
    unit: { selector: input.unit.selector, type: input.unit.type }, ...(part ? { part } : {}),
    ...(input.extensions === undefined ? {} : { extensions: input.extensions }) })
}
function normalizeFile(input: Record<string, unknown>): OfficeResourceRefFile {
  if (input.kind === 'self') return { kind: 'self' }
  if (input.kind === 'relative' && typeof input.path === 'string' && input.path) return { kind: 'relative', path: input.path }
  if (input.kind === 'uri' && typeof input.uri === 'string' && input.uri) return { kind: 'uri', uri: input.uri }
  throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefUnsupported, input)
}
export function officeResourceRefUnitType(ref: OfficeResourceRef): 1 | 2 {
  if (ref.unit.type === 'doc') return 1
  if (ref.unit.type === 'sheet') return 2
  throw new EmbedError(EmbedErrorCode.LocalRuntimeResourceRefDataUnitTypeUnsupported, ref.unit.type)
}
