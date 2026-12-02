import { DOMParser, XMLSerializer, type Document as XmlDocument } from '@xmldom/xmldom'
import { OfficeOleError, type OfficeOleFile } from '../../domain/office-ole-attachment'
export { OFFICE_OLE_DRAWING_TYPE } from '../../domain/office-ole-attachment'

const RELATIONSHIPS_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
const VML_NS = 'urn:schemas-microsoft-com:vml'
export interface OfficeOleOpcRelationship { id: string; kind: string; target: string; external: boolean }

/** Only OPC metadata is interpreted here. Office content still uses the one
 * Rust parser; this ponyfill also works in headless and Worker snapshot hosts. */
export function parseOfficeOleXml(source: string): XmlDocument {
  if (source.length > 16 * 1024 * 1024 || /<!DOCTYPE|<!ENTITY/iu.test(source))
    throw new OfficeOleError('OLE_INVALID_SOURCE', '附件 OPC XML 超过预算或包含实体声明。')
  try {
    return new DOMParser({ onError: (_level, message) => { throw new Error(message) } }).parseFromString(source, 'application/xml')
  } catch (error) {
    throw new OfficeOleError('OLE_INVALID_SOURCE', `附件 OPC XML 无效：${error instanceof Error ? error.message : String(error)}`)
  }
}
export function officeOleRelationshipsPart(owner: string): string {
  const components = owner.split('/'), name = components.pop()!
  return [...components, '_rels', `${name}.rels`].join('/')
}
export function officeOleRelationshipsXml(relationships: readonly OfficeOleOpcRelationship[]): string {
  const document = parseOfficeOleXml(`<Relationships xmlns="${RELATIONSHIPS_NS}"/>`)
  for (const relationship of relationships) {
    const node = document.createElementNS(RELATIONSHIPS_NS, 'Relationship')
    node.setAttribute('Id', relationship.id); node.setAttribute('Type', relationship.kind); node.setAttribute('Target', relationship.target)
    if (relationship.external) node.setAttribute('TargetMode', 'External')
    document.documentElement!.appendChild(node)
  }
  return new XMLSerializer().serializeToString(document)
}
export function officeOleRelationshipsFromFile(file: OfficeOleFile): OfficeOleOpcRelationship[] | undefined {
  if (file.dataBase64 === undefined) return
  const bytes = Uint8Array.from(atob(file.dataBase64), value => value.charCodeAt(0))
  const encoding = bytes[0] === 0xff && bytes[1] === 0xfe ? 'utf-16le' : bytes[0] === 0xfe && bytes[1] === 0xff ? 'utf-16be' : 'utf-8'
  const document = parseOfficeOleXml(new TextDecoder(encoding, { fatal: true }).decode(bytes)), root = document.documentElement
  if (!root || root.localName !== 'Relationships' || root.namespaceURI !== RELATIONSHIPS_NS)
    throw new OfficeOleError('OLE_INVALID_SOURCE', '附件子 part 的关系文件根元素无效。')
  const nodes = root.getElementsByTagNameNS(RELATIONSHIPS_NS, 'Relationship')
  if (nodes.length > 2048) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '附件子 part 关系数量超过预算。')
  const ids = new Set<string>(), result: OfficeOleOpcRelationship[] = []
  for (let index = 0; index < nodes.length; index++) {
    const node = nodes.item(index)!, id = node.getAttribute('Id'), kind = node.getAttribute('Type'), target = node.getAttribute('Target')
    const mode = node.getAttribute('TargetMode')
    if (!id || !kind || !target || ids.has(id) || mode && mode !== 'External' && mode !== 'Internal')
      throw new OfficeOleError('OLE_INVALID_SOURCE', '附件子 part 的关系身份或目标无效。')
    ids.add(id); result.push({ id, kind, target, external: mode === 'External' })
  }
  return result
}
export function officeOleLegacyShapeTypes(source: string): string[] {
  const document = parseOfficeOleXml(source), nodes = document.getElementsByTagNameNS(VML_NS, 'shapetype')
  if (nodes.length > 2048) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '附件 VML 类型数量超过预算。')
  const serializer = new XMLSerializer(), result: string[] = []
  for (let index = 0; index < nodes.length; index++) result.push(serializer.serializeToString(nodes.item(index)!))
  return result
}
/** Native geometry is a fallback only when the public drawing lacks a frame. */
export function officeOleNativeExtent(source: string): { width: number; height: number } | undefined {
  const document = parseOfficeOleXml(source), shapes = document.getElementsByTagNameNS(VML_NS, 'shape')
  const style = shapes.item(0)?.getAttribute('style')
  if (!style) return
  const properties = Object.fromEntries(style.split(';').flatMap(value => {
    const colon = value.indexOf(':'); return colon < 0 ? [] : [[value.slice(0, colon).trim(), value.slice(colon + 1).trim()]]
  }))
  const dimension = (value: string | undefined) => {
    const match = value?.match(/^([+-]?(?:\d+(?:\.\d*)?|\.\d+))(pt|px|in|cm|mm)?$/u)
    if (!match) return
    const scales: Record<string, number> = { pt: 4 / 3, px: 1, in: 96, cm: 96 / 2.54, mm: 96 / 25.4 }
    const number = Number(match[1]) * (scales[match[2] ?? 'px'] ?? 1)
    return Number.isFinite(number) && number > 0 && number <= 100_000 ? number : undefined
  }
  const width = dimension(properties.width), height = dimension(properties.height)
  return width !== undefined && height !== undefined ? { width, height } : undefined
}
