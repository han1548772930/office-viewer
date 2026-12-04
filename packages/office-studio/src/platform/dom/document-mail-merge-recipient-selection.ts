import { browserDocumentCustomXmlPackageRuntime } from './custom-xml-runtime'
import type { DocumentMailMergeRecipientSelection } from '../../features/document/services/document-mail-merge-recipient-selection'

export function decodeDocumentMailMergePart(data: string): Uint8Array<ArrayBuffer> {
  const binary = atob(data), bytes = new Uint8Array(binary.length)
  for (let index = 0; index < bytes.length; index++) bytes[index] = binary.charCodeAt(index)
  return bytes
}

const namespaces = new Set([
  'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
  'http://purl.oclc.org/ooxml/wordprocessingml/main', 'http://schemas.microsoft.com/office/word/2006/wordml',
])

/** MS-OI29500 §2.1.382 (uniqueTag): Word also stores the row hash as a
 * little-endian 32-bit prefix in a zero-filled 64-WCHAR uniqueTag. */
export function readDocumentMailMergeRecipientSelection(dataBase64: string): DocumentMailMergeRecipientSelection {
  if (dataBase64.length > 6_000_000) throw new RangeError('原生收件人筛选超过大小限制。')
  const bytes = decodeDocumentMailMergePart(dataBase64)
  const encoding = bytes[0] === 255 && bytes[1] === 254 ? 'utf-16le' : bytes[0] === 254 && bytes[1] === 255 ? 'utf-16be' : 'utf-8'
  const source = new TextDecoder(encoding, { fatal: true }).decode(bytes)
  browserDocumentCustomXmlPackageRuntime.validate(source)
  const root = new DOMParser().parseFromString(source, 'application/xml').documentElement
  const namespace = root.namespaceURI ?? ''
  if (root.localName !== 'recipients' || !namespaces.has(namespace)) throw new TypeError('原生收件人筛选部件无效。')
  if (root.children.length > 100_000) throw new RangeError('原生收件人筛选记录太多。')
  const hashes = new Map<number, boolean>()
  const packedColumns = new Set<number>()
  for (const row of Array.from(root.children)) {
    if (row.namespaceURI !== namespace || row.localName !== 'recipientData') throw new TypeError('原生收件人筛选记录格式不受支持。')
    const children = Array.from(row.children)
    if (children.some(node => node.namespaceURI !== namespace || !['active', 'hash', 'column', 'uniqueTag'].includes(node.localName))) {
      throw new TypeError('原生收件人筛选记录含有不支持的选项。')
    }
    const value = (name: string) => {
      const elements = children.filter(node => node.localName === name)
      if (elements.length > 1) throw new TypeError('原生收件人筛选属性重复。')
      return elements[0]
    }
    const activeElement = value('active'), setting = activeElement?.getAttributeNS(namespace, 'val')
    if (setting != null && !['1', '0', 'true', 'false', 'on', 'off'].includes(setting)) throw new TypeError('原生收件人筛选状态无效。')
    const active = setting == null || ['1', 'true', 'on'].includes(setting)
    const decimal = value('hash'), tag = value('uniqueTag'), column = value('column')?.getAttributeNS(namespace, 'val')
    let hash: number
    if (decimal && !tag && column == null) {
      const string = decimal.getAttributeNS(namespace, 'val')
      const numeric = string !== null && /^[+-]?\d{1,10}$/u.test(string) ? Number(string) : NaN
      if (!Number.isInteger(numeric) || numeric < -2_147_483_648 || numeric > 4_294_967_295) throw new TypeError('原生收件人哈希无效。')
      hash = numeric >>> 0
    } else if (tag && !decimal && column != null && /^\d{1,10}$/u.test(column) && Number(column) <= 2_147_483_647) {
      const base64 = (tag.getAttributeNS(namespace, 'val') ?? tag.textContent ?? '').replace(/[\t\r\n ]/gu, '')
      if (base64.length !== 172) throw new TypeError('原生收件人的唯一字段键格式不受支持。')
      const packed = decodeDocumentMailMergePart(base64)
      if (packed.length !== 128 || packed.subarray(4).some(byte => byte !== 0)) throw new TypeError('原生收件人的唯一字段键格式不受支持。')
      hash = new DataView(packed.buffer).getUint32(0, true)
      packedColumns.add(Number(column))
    } else throw new TypeError('原生收件人的唯一字段键格式不受支持。')
    const previous = hashes.get(hash)
    if (previous !== undefined && previous !== active) throw new Error('原生收件人筛选包含冲突的包含和排除项。')
    hashes.set(hash, active)
  }
  return { hashes, ...(packedColumns.size ? { packedColumns: [...packedColumns] } : {}) }
}
