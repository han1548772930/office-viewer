import { MAX_PAGE_CONTENT_OBJECTS } from '../features/pdf/pdf-content-object-model.ts'
import { assertPdfControlData } from '../features/pdf/pdf-control-data.ts'
import { workbookCommandParamsSignature } from './workbook-command-guards.ts'

const localFields = ['signal', 'onMetrics', 'onProgress', 'onPrepared'] as const
const secrets = ['password', 'openingPassword', 'ownerPassword']

function fields(input: unknown): Record<string, unknown> {
  if (!input || typeof input !== 'object' || ![null, Object.prototype].includes(Object.getPrototypeOf(input))
    || Object.getOwnPropertySymbols(input).length) throw new TypeError('Invalid PDF output request.')
  const data: Record<string, unknown> = Object.create(null)
  for (const [key, descriptor] of Object.entries(Object.getOwnPropertyDescriptors(input))) {
    if (!descriptor.enumerable || !('value' in descriptor)) throw new TypeError('PDF output requires plain data fields.')
    data[key] = descriptor.value
  }
  return data
}

function splitOptions(options: unknown) {
  const data = fields(options), local: Record<string, unknown> = Object.create(null)
  for (const key of localFields) {
    if (!Object.hasOwn(data, key)) continue
    const value = data[key]
    if (value !== undefined && (key === 'signal' ? !(value instanceof AbortSignal) : typeof value !== 'function')) {
      throw new TypeError('Invalid PDF output callback or signal.')
    }
    local[key] = value
    delete data[key]
  }
  return { data, local }
}

/** Clone only DTOs. The signal and host callbacks must retain their identities. */
export function snapshotPdfOutputOptions<T extends object>(options: T): T {
  const { data, local } = splitOptions(options)
  for (const name of secrets) delete data[name]
  assertPdfControlData(data, true)
  // Read descriptor values, including Vue-backed plain DTOs that structuredClone rejects.
  function copy(value: unknown): unknown {
    if (Array.isArray(value)) return value.map(copy)
    if (!value || typeof value !== 'object') return value
    return Object.fromEntries(Object.entries(fields(value)).map(([key, field]) => [key, copy(field)]))
  }
  return { ...(copy(data) as Record<string, unknown>), ...local } as T
}

function readRequest(params: unknown, clipboard = false) {
  const data = fields(params)
  const images: unknown[] = []
  if (clipboard && data.data !== undefined) {
    // Blob contents are immutable. Keep their identities out of the DTO signature.
    const payload = (value: unknown) => {
      const item = fields(value)
      images.push(item.image)
      delete item.image
      return item
    }
    if (Array.isArray(data.data)) {
      if (data.data.length > MAX_PAGE_CONTENT_OBJECTS) throw new RangeError('Invalid PDF clipboard batch.')
      data.data = Array.from(data.data, payload)
    } else data.data = payload(data.data)
  }
  const controls = splitOptions(data.options === undefined ? {} : data.options)
  if (secrets.some(name => Object.hasOwn(data, name) || Object.hasOwn(controls.data, name))) {
    throw new TypeError('Use the PDF facade for password-protected files.')
  }
  if (data.options !== undefined) data.options = controls.data
  assertPdfControlData(data, true)
  return { signature: workbookCommandParamsSignature(data), images, local: controls.local, format: data.format }
}

export function capturePdfOutputRequest(params: unknown, clipboard = false) {
  const original = readRequest(params, clipboard)
  return { format: original.format, assertCurrent() {
    const current = readRequest(params, clipboard)
    if (current.signature !== original.signature || current.images.length !== original.images.length
      || current.images.some((image, index) => image !== original.images[index]) || localFields.some(key => current.local[key] !== original.local[key]
      || Object.hasOwn(current.local, key) !== Object.hasOwn(original.local, key))) {
      throw new DOMException('PDF output request changed.', 'AbortError')
    }
    const signal = original.local.signal as AbortSignal | undefined
    signal?.throwIfAborted()
  } }
}
