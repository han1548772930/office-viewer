import { DocumentPaginationError, type DocumentPaginationGraphMetrics } from './document-pagination-protocol'

interface ViewConstructor { new(buffer: ArrayBuffer, byteOffset: number, length?: number): ArrayBufferView; readonly prototype: object }
interface GraphFrame { step(): boolean }
export interface DocumentGraphCapture<T> { value: T; buffers: ArrayBuffer[]; metrics: DocumentPaginationGraphMetrics }
const viewConstructors: ViewConstructor[] = [Int8Array, Uint8Array, Uint8ClampedArray, Int16Array, Uint16Array,
  Int32Array, Uint32Array, Float32Array, Float64Array, BigInt64Array, BigUint64Array]
const typedArrayPrototype: object = Object.getPrototypeOf(Uint8Array.prototype)
function nativeViewField<T>(source: object, prototype: object, field: string): T {
  const getter = Object.getOwnPropertyDescriptor(prototype, field)?.get
  if (!getter) throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '浏览器缺少标准缓冲区访问器。')
  return Reflect.apply(getter, source, []) as T
}

/** Copy a bounded structured graph in slices, preserving aliases, Map keys and
 * typed views. Buffers belong to this capture and can safely be transferred;
 * neither the author model nor a shaping-cache/WASM view is detached. Object
 * sizes are explicit estimates, not a measurement of the JS engine's heap. */
export async function captureDocumentGraph<T>(value: T, options: {
  maximumBytes: number; checkCurrent(): void; unwrap?(value: object): object
}): Promise<DocumentGraphCapture<T>> {
  if (!Number.isSafeInteger(options.maximumBytes) || options.maximumBytes <= 0)
    throw new DocumentPaginationError('DOC_PAGINATION_MEMORY_LIMIT', '文档分页结构预算无效。')
  const seen = new Map<object, unknown>(), frames: GraphFrame[] = [], buffers: ArrayBuffer[] = []
  const metrics: DocumentPaginationGraphMetrics = { estimatedBytes: 0, controlBytes: 0, bufferBytes: 0, bufferCopies: 0 }
  const reserve = (bytes: number, buffer = false): void => {
    if (!Number.isSafeInteger(bytes) || bytes < 0 || metrics.estimatedBytes + bytes > options.maximumBytes)
      throw new DocumentPaginationError('DOC_PAGINATION_MEMORY_LIMIT', '文档分页结构超过传输与内存预算。')
    metrics.estimatedBytes += bytes
    if (buffer) { metrics.bufferBytes += bytes; metrics.bufferCopies++ } else metrics.controlBytes += bytes
  }
  const copy = (source: unknown): unknown => {
    if (source === null || source === undefined) { reserve(8); return source }
    if (typeof source === 'string') { reserve(source.length * 2 + 16); return source }
    if (typeof source === 'number' || typeof source === 'boolean' || typeof source === 'bigint') { reserve(8); return source }
    if (typeof source !== 'object') throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '文档分页结构包含不可传输的值。')
    source = options.unwrap?.(source) ?? source
    const object = source as object
    if (seen.has(object)) return seen.get(object)
    if (source instanceof ArrayBuffer) {
      if (Object.getPrototypeOf(source) !== ArrayBuffer.prototype || Reflect.ownKeys(source).length)
        throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页缓冲区不能携带自定义属性或类。')
      reserve(source.byteLength, true)
      const target = new ArrayBuffer(source.byteLength), from = new Uint8Array(source), to = new Uint8Array(target)
      seen.set(object, target); buffers.push(target)
      let offset = 0
      frames.push({ step: () => { const end = Math.min(from.length, offset + 1024 * 1024); to.set(from.subarray(offset, end), offset); offset = end; return offset >= from.length } })
      return target
    }
    if (ArrayBuffer.isView(source)) {
      const prototype = Object.getPrototypeOf(source), constructor = viewConstructors.find(candidate => candidate.prototype === prototype)
      if (prototype !== DataView.prototype && !constructor)
        throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页不接受自定义 TypedArray 类。')
      if (['buffer', 'byteOffset', 'byteLength', 'length'].some(field => Object.hasOwn(source, field)))
        throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页内存视图不能覆盖标准缓冲区字段。')
      const fields = prototype === DataView.prototype ? DataView.prototype : typedArrayPrototype
      const originalBuffer = nativeViewField<ArrayBuffer>(source, fields, 'buffer')
      if (!(originalBuffer instanceof ArrayBuffer)) throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '共享内存需要独立的分页能力协议。')
      const offset = nativeViewField<number>(source, fields, 'byteOffset')
      const length = nativeViewField<number>(source, fields, prototype === DataView.prototype ? 'byteLength' : 'length')
      const buffer = copy(originalBuffer) as ArrayBuffer
      const target = prototype === DataView.prototype ? new DataView(buffer, offset, length) : new constructor!(buffer, offset, length)
      reserve(32); seen.set(object, target); return target
    }
    if (source instanceof Date) {
      if (Object.getPrototypeOf(source) !== Date.prototype || Reflect.ownKeys(source).length)
        throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页日期不能携带自定义属性或类。')
      reserve(24); const target = new Date(Date.prototype.getTime.call(source)); seen.set(object, target); return target
    }
    if (source instanceof Map) {
      if (Object.getPrototypeOf(source) !== Map.prototype || Reflect.ownKeys(source).length)
        throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页 Map 不能携带自定义属性或类。')
      reserve(48 + nativeViewField<number>(source, Map.prototype, 'size') * 24)
      const target = new Map(), entries = Map.prototype.entries.call(source); seen.set(object, target)
      frames.push({ step: () => { const entry = entries.next(); if (entry.done) return true; target.set(copy(entry.value[0]), copy(entry.value[1])); return false } }); return target
    }
    if (source instanceof Set) {
      if (Object.getPrototypeOf(source) !== Set.prototype || Reflect.ownKeys(source).length)
        throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页 Set 不能携带自定义属性或类。')
      reserve(48 + nativeViewField<number>(source, Set.prototype, 'size') * 16)
      const target = new Set(), entries = Set.prototype.values.call(source); seen.set(object, target)
      frames.push({ step: () => { const entry = entries.next(); if (entry.done) return true; target.add(copy(entry.value)); return false } }); return target
    }
    if (Array.isArray(source)) {
      if (Object.getPrototypeOf(source) !== Array.prototype || Reflect.ownKeys(source).some(key => typeof key !== 'string'
        || key !== 'length' && !/^(?:0|[1-9]\d*)$/u.test(key)))
        throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页数组不能携带自定义属性或类。')
      reserve(32 + source.length * 8); const target = new Array<unknown>(source.length), array = source; let index = 0; seen.set(object, target)
      frames.push({ step: () => { if (index >= array.length) return true; const key = String(index++), descriptor = Object.getOwnPropertyDescriptor(array, key)
        if (descriptor) { if (!('value' in descriptor)) throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页数组不能包含访问器。'); target[Number(key)] = copy(descriptor.value) } return false } }); return target
    }
    const prototype = Object.getPrototypeOf(source)
    if (prototype !== Object.prototype && prototype !== null) throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页只接受领域数据和标准结构类型。')
    const keys = Reflect.ownKeys(object)
    reserve(32 + keys.length * 16)
    const target: Record<string, unknown> = Object.create(prototype); let index = 0; seen.set(object, target)
    frames.push({ step: () => { if (index >= keys.length) return true; const key = keys[index++]
      if (typeof key !== 'string') throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页数据不能包含 Symbol 字段。')
      const descriptor = Object.getOwnPropertyDescriptor(object, key)
      if (!descriptor || !descriptor.enumerable || !('value' in descriptor)) throw new DocumentPaginationError('DOC_PAGINATION_INVALID_INPUT', '分页数据字段必须是可枚举的数据属性。')
      reserve(key.length * 2); Object.defineProperty(target, key, { value: copy(descriptor.value), enumerable: true, writable: true, configurable: true }); return false
    } }); return target
  }
  options.checkCurrent()
  const result = copy(value) as T
  let limit = performance.now() + 8
  while (frames.length) {
    const frame = frames[frames.length - 1]!
    if (frame.step()) { if (frames[frames.length - 1] === frame) frames.pop(); else frames.splice(frames.indexOf(frame), 1) }
    if (performance.now() >= limit) { await new Promise<void>(resolve => setTimeout(resolve, 0)); options.checkCurrent(); limit = performance.now() + 8 }
  }
  options.checkCurrent()
  return { value: result, buffers, metrics }
}
