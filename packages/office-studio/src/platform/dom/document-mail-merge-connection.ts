import { browserDocumentCustomXmlPackageRuntime } from './custom-xml-runtime'
import { resolveDocumentCustomXmlTarget, documentCustomXmlPartKey } from '../../domain/document-custom-xml'
import type { DocumentMailMergeConnection } from '../../features/document/model/document-mail-merge-connection'

export interface DocumentMailMergeConnectionDetails {
  dataSource?: { target: string; external: boolean; partName?: string }
  headerSource?: { target: string; external: boolean; partName?: string }
  query?: string
  table?: string
  sourceType?: string
  firstRowHeader?: boolean
  hasRecipientSelection: boolean
}

/** Read only native Word namespaces; untrusted extension elements cannot
 * redirect a connection. Parsing this descriptor never performs network IO. */
export function readDocumentMailMergeConnection(connection: DocumentMailMergeConnection): DocumentMailMergeConnectionDetails {
  browserDocumentCustomXmlPackageRuntime.validate(connection.sourceXml)
  const root = new DOMParser().parseFromString(connection.sourceXml, 'application/xml').documentElement
  const word = ['http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main']
  const relationships = ['http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'http://purl.oclc.org/ooxml/officeDocument/relationships']
  if (!word.includes(root.namespaceURI ?? '') || root.localName !== 'mailMerge') throw new TypeError('邮件合并连接不是原生 Word mailMerge。')
  const child = (parent: Element, name: string) => {
    const matches = Array.from(parent.children).filter(node => word.includes(node.namespaceURI ?? '') && node.localName === name)
    if (matches.length > 1) throw new TypeError(`邮件合并连接属性重复：${name}`)
    return matches[0]
  }
  const value = (node: Element | undefined) => (node && word.map(namespace => node.getAttributeNS(namespace, 'val')).find(value => value !== null)) ?? undefined
  const relation = (node: Element | undefined) => {
    if (!node) return undefined
    const id = relationships.map(namespace => node.getAttributeNS(namespace, 'id')).find(value => value !== null)
    const edge = connection.package.relationships.find(edge => edge.id === id)
    if (!id || !edge) throw new TypeError('邮件合并数据源关系已丢失。')
    if (edge.external) return { target: edge.target, external: true }
    const partName = resolveDocumentCustomXmlTarget(connection.package.ownerPart, edge.target)
    if (!connection.package.parts.some(part => documentCustomXmlPartKey(part.partName) === documentCustomXmlPartKey(partName))) throw new TypeError('邮件合并数据源部件已丢失。')
    return { target: edge.target, external: false, partName }
  }
  const odso = child(root, 'odso'), firstRow = odso && child(odso, 'fHdr'), headerValue = value(firstRow)
  if (headerValue !== undefined && !['true', 'false', '1', '0', 'on', 'off'].includes(headerValue)) throw new TypeError('原生邮件合并的首行表头设置无效。')
  const firstRowHeader = odso ? !!firstRow && (headerValue === undefined || ['true', '1', 'on'].includes(headerValue)) : undefined
  const hasRecipientSelection = !!odso && Array.from(odso.children).some(node => word.includes(node.namespaceURI ?? '') && node.localName === 'recipientData')
  return { dataSource: relation(child(root, 'dataSource') ?? (odso && child(odso, 'src'))), headerSource: relation(child(root, 'headerSource')),
    query: value(child(root, 'query')), table: odso ? value(child(odso, 'table')) : undefined, sourceType: value(child(root, 'dataType')), firstRowHeader, hasRecipientSelection }
}
