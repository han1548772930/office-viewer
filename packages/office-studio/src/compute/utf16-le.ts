/** Encode JavaScript code units directly, including isolated surrogates. */
export function writeUtf16LE(value: string, bytes: Uint8Array, offset: number, start = 0, end = value.length): void {
  for (let index = start; index < end; index++) {
    const unit = value.charCodeAt(index), position = offset + index * 2
    bytes[position] = unit & 255
    bytes[position + 1] = unit >>> 8
  }
}
