/** Inspect control DTOs before reads or spreads can invoke user accessors. */
export function assertPdfControlData(input: unknown, denseArrays = false): void {
  pdfControlSize(input, denseArrays)
}

export function pdfControlSize(input: unknown, denseArrays: boolean): { bytes: number; work: number } {
  const visiting = new Set<object>()
  const maxBytes = 16 * 1024 * 1024
  let work = 0, bytes = 0
  function inspect(value: unknown, depth: number): void {
    if (++work > 100_000 || depth > 128) throw new RangeError('PDF control data exceeds its structure budget.')
    if (typeof value === 'string') {
      if (value.length > maxBytes - bytes) throw new RangeError('PDF control data exceeds its byte budget.')
      // Count the UTF-8 replacement bytes for lone surrogates as TextEncoder
      // does, without allocating a potentially oversized encoded buffer.
      for (let at = 0; at < value.length; at++) {
        const code = value.charCodeAt(at)
        bytes += code < 0x80 ? 1 : code < 0x800 ? 2 : 3
        if (code >= 0xd800 && code <= 0xdbff && value.charCodeAt(at + 1) >= 0xdc00 && value.charCodeAt(at + 1) <= 0xdfff) {
          bytes++; at++
        }
        if (bytes > maxBytes) throw new RangeError('PDF control data exceeds its byte budget.')
      }
      return
    }
    if (value === null || value === undefined || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value)) return
    if (typeof value !== 'object' || visiting.has(value)) throw new TypeError('PDF control data must be finite and acyclic.')
    const array = Array.isArray(value)
    const prototype = Object.getPrototypeOf(value)
    if ((array ? prototype !== Array.prototype : ![Object.prototype, null].includes(prototype)) || Object.getOwnPropertySymbols(value).length) {
      throw new TypeError('PDF control data must contain plain objects and arrays.')
    }
    if (array && denseArrays && (value.length > 100_000 || Object.keys(value).length !== value.length
      || Object.keys(value).some((key, index) => key !== String(index)))) throw new TypeError('Invalid PDF control array.')
    visiting.add(value)
    for (const [key, field] of Object.entries(Object.getOwnPropertyDescriptors(value))) {
      if (array && key === 'length') continue
      if (!field.enumerable || !('value' in field)) throw new TypeError('PDF control data cannot contain accessors or hidden fields.')
      inspect(key, depth + 1)
      inspect(field.value, depth + 1)
    }
    visiting.delete(value)
  }
  inspect(input, 0)
  return { bytes, work }
}
