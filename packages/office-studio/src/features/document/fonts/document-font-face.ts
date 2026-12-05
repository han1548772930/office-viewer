import { DocumentFontAssetError } from './document-font-assets'

const padded = (value: number) => Math.ceil(value / 4) * 4
const tagAt = (view: DataView, offset: number) => String.fromCharCode(view.getUint8(offset), view.getUint8(offset + 1), view.getUint8(offset + 2), view.getUint8(offset + 3))
function checksum(view: DataView, start: number, length: number): number {
  let value = 0
  for (let index = 0; index < length; index += 4) value = (value + view.getUint32(start + index)) >>> 0
  return value
}
/** FontFace cannot choose an arbitrary TTC index. Extract the real selected
 * sfnt with relocated tables and the standard head checksum adjustment. */
export function extractDocumentFontFace(bytes: Uint8Array, faceIndex = 0): Uint8Array<ArrayBuffer> {
  if (bytes.byteLength < 12 || bytes.byteLength > 64 * 1024 * 1024 || !Number.isSafeInteger(faceIndex) || faceIndex < 0) throw new DocumentFontAssetError('DOC_FONT_INVALID', '字体文件或字面索引无效。')
  const source = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength), collection = tagAt(source, 0) === 'ttcf'
  let face = 0
  if (collection) {
    const count = source.getUint32(8)
    if (!count || count > 65_536 || 12 + count * 4 > bytes.length || faceIndex >= count) throw new DocumentFontAssetError('DOC_FONT_FACE_INDEX', '字体集合字面索引越界。')
    face = source.getUint32(12 + faceIndex * 4)
  } else if (faceIndex !== 0) throw new DocumentFontAssetError('DOC_FONT_FACE_INDEX', '独立字体只有索引0。')
  if (face + 12 > bytes.length || source.getUint32(face) !== 0x00010000 && tagAt(source, face) !== 'OTTO') throw new DocumentFontAssetError('DOC_FONT_FORMAT', '只接受真实 TrueType、OpenType 或字体集合。')
  const count = source.getUint16(face + 4)
  if (!count || count > 256 || face + 12 + count * 16 > bytes.length) throw new DocumentFontAssetError('DOC_FONT_FORMAT', '字体表目录无效。')
  const tables: Array<{ tag: string; source: number; length: number; offset: number }> = [], tags = new Set<string>()
  let dataSize = 0
  for (let index = 0; index < count; index++) {
    const entry = face + 12 + index * 16, tag = tagAt(source, entry), offset = source.getUint32(entry + 8), length = source.getUint32(entry + 12)
    if (tags.has(tag) || offset + length > bytes.length || dataSize + padded(length) > 64 * 1024 * 1024) throw new DocumentFontAssetError('DOC_FONT_FORMAT', '字体表范围、重复标签或体积无效。')
    tags.add(tag)
    // Relocation invalidates a source signature. Preserve the signed bytes in
    // the asset, and omit DSIG only from this derived browser/shaper face.
    if (tag !== 'DSIG') { tables.push({ tag, source: offset, length, offset: 0 }); dataSize += padded(length) }
  }
  if (!tags.has('head') || !tags.has('cmap') || !tags.has('maxp')) throw new DocumentFontAssetError('DOC_FONT_FORMAT', '字体缺少 head、cmap 或 maxp 表。')
  const outputCount = tables.length, size = 12 + outputCount * 16 + dataSize
  if (size > 64 * 1024 * 1024) throw new DocumentFontAssetError('DOC_FONT_MEMORY_LIMIT', '提取字体字面超过64MiB预算。')
  let nextOffset = 12 + outputCount * 16
  for (const table of tables) { table.offset = nextOffset; nextOffset += padded(table.length) }
  const output = new Uint8Array(size), target = new DataView(output.buffer)
  output.set(bytes.subarray(face, face + 12)); let power = 1, selector = 0
  while (power * 2 <= outputCount) { power *= 2; selector++ }
  target.setUint16(4, outputCount); target.setUint16(6, power * 16); target.setUint16(8, selector); target.setUint16(10, outputCount * 16 - power * 16)
  let head: number | undefined
  for (const [index, table] of tables.entries()) {
    const entry = 12 + index * 16
    for (let character = 0; character < 4; character++) target.setUint8(entry + character, table.tag.charCodeAt(character))
    output.set(bytes.subarray(table.source, table.source + table.length), table.offset)
    if (table.tag === 'head') {
      if (table.length < 54) throw new DocumentFontAssetError('DOC_FONT_FORMAT', '字体 head 表过短。')
      head = table.offset; target.setUint32(head + 8, 0)
    }
    target.setUint32(entry + 8, table.offset); target.setUint32(entry + 12, table.length)
    target.setUint32(entry + 4, checksum(target, table.offset, padded(table.length)))
  }
  target.setUint32(head! + 8, (0xB1B0AFBA - checksum(target, 0, size)) >>> 0)
  return output
}
