import { cloneModel } from '../../../domain/serialization'

export interface DocumentMailMergeRelationship { id: string; kind: string; target: string; external: boolean }
export interface DocumentMailMergeConnection {
  version: 1
  sourceXml: string
  package: { version: 1; ownerPart: string; relationships: DocumentMailMergeRelationship[];
    parts: Array<{ partName: string; contentType: string; dataBase64: string; relationships?: DocumentMailMergeRelationship[] }> }
}

/** Typed persistence boundary. Native XML and dependency identities receive a
 * second namespace/OPC validation in the browser adapter and Rust writer. */
export function normalizeDocumentMailMergeConnection(input: unknown): DocumentMailMergeConnection {
  if (!input || typeof input !== 'object') throw new TypeError('邮件合并连接必须为对象。')
  const value = input as DocumentMailMergeConnection, source = value.package
  if (value.version !== 1 || typeof value.sourceXml !== 'string' || value.sourceXml.length > 262144
    || !source || source.version !== 1 || typeof source.ownerPart !== 'string' || !source.ownerPart || source.ownerPart.length > 4096
    || !Array.isArray(source.parts) || source.parts.length > 2048) throw new TypeError('邮件合并连接版本或部件无效。')
  const relationships = (items: DocumentMailMergeRelationship[]) => {
    if (!Array.isArray(items) || items.length > 2048) throw new RangeError('邮件合并连接关系超出预算。')
    const ids = new Set<string>()
    for (const item of items) {
      if (!item || typeof item.id !== 'string' || !item.id || item.id.length > 4096 || ids.has(item.id)
        || typeof item.kind !== 'string' || !item.kind || item.kind.length > 4096 || typeof item.target !== 'string'
        || !item.target || item.target.length > 32768 || typeof item.external !== 'boolean') throw new TypeError('邮件合并连接关系无效。')
      ids.add(item.id)
    }
  }
  relationships(source.relationships)
  let bytes = 0
  const names = new Set<string>()
  for (const part of source.parts) {
    if (!part || typeof part.partName !== 'string' || !part.partName || part.partName.length > 4096 || names.has(part.partName.toLowerCase())
      || typeof part.contentType !== 'string' || !part.contentType || typeof part.dataBase64 !== 'string'
      || part.dataBase64.length > Math.ceil(16 * 1024 * 1024 / 3) * 4 || part.dataBase64.length % 4
      || !/^[A-Za-z0-9+/]*={0,2}$/.test(part.dataBase64)) throw new TypeError('邮件合并连接资源无效。')
    names.add(part.partName.toLowerCase()); bytes += part.dataBase64.length * 3 / 4
    if (bytes > 64 * 1024 * 1024) throw new RangeError('邮件合并连接资源超出预算。')
    relationships(part.relationships ?? [])
  }
  return cloneModel(value)
}
