import { extractDocumentFontFace } from './document-font-face'
import { DocumentFontAssetError } from './document-font-assets'

export interface DocumentFontFaceInfo { family?: string; weight: number; style: 'normal' | 'italic'; faceCount: number; embeddingFlags?: number }
export function inspectDocumentFontFace(bytes: Uint8Array, faceIndex = 0): DocumentFontFaceInfo {
  const face = extractDocumentFontFace(bytes, faceIndex), view = new DataView(face.buffer, face.byteOffset, face.byteLength),
    tables = new Map<string, { offset: number; length: number }>()
  for (let index = 0; index < view.getUint16(4); index++) {
    const entry = 12 + index * 16, tag = String.fromCharCode(...face.subarray(entry, entry + 4))
    tables.set(tag, { offset: view.getUint32(entry + 8), length: view.getUint32(entry + 12) })
  }
  const head = tables.get('head')!, os2 = tables.get('OS/2'), macStyle = view.getUint16(head.offset + 44),
    info: DocumentFontFaceInfo = { weight: os2 && os2.length >= 10 ? Math.max(1, Math.min(1000, view.getUint16(os2.offset + 4))) : macStyle & 1 ? 700 : 400,
      style: macStyle & 2 ? 'italic' : 'normal', faceCount: bytes[0] === 0x74 && bytes[1] === 0x74 && bytes[2] === 0x63 && bytes[3] === 0x66
        ? new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength).getUint32(8) : 1,
      ...(os2 && os2.length >= 10 ? { embeddingFlags: view.getUint16(os2.offset + 8) } : {}) }
  if (os2 && os2.length >= 64 && view.getUint16(os2.offset + 62) & 1) info.style = 'italic'
  const name = tables.get('name')
  if (!name || name.length < 6) return info
  const count = view.getUint16(name.offset + 2), storage = view.getUint16(name.offset + 4)
  if (6 + count * 12 > name.length || storage > name.length) throw new DocumentFontAssetError('DOC_FONT_FORMAT', '字体名称目录越界。')
  const candidates: Array<{ value: string; score: number }> = []
  for (let index = 0; index < count; index++) {
    const entry = name.offset + 6 + index * 12, platform = view.getUint16(entry), language = view.getUint16(entry + 4), nameId = view.getUint16(entry + 6),
      length = view.getUint16(entry + 8), offset = view.getUint16(entry + 10), start = name.offset + storage + offset
    if (nameId !== 1 && nameId !== 16) continue
    if (storage + offset + length > name.length) throw new DocumentFontAssetError('DOC_FONT_FORMAT', '字体字族名称越界。')
    let value = ''
    if (platform === 0 || platform === 3) {
      if (length % 2) continue
      for (let character = 0; character < length; character += 2) value += String.fromCharCode(view.getUint16(start + character))
    } else if (platform === 1) {
      try { value = new TextDecoder('macintosh').decode(face.subarray(start, start + length)) } catch { continue }
    }
    value = value.trim()
    if (value && value.length <= 256 && !/[\u0000-\u001f"'\\]/u.test(value)) candidates.push({ value, score: (nameId === 16 ? 100 : 0) + (language === 0x409 ? 20 : language === 0 ? 10 : 0) + (platform === 3 ? 5 : 0) })
  }
  info.family = candidates.sort((a, b) => b.score - a.score)[0]?.value
  return info
}
