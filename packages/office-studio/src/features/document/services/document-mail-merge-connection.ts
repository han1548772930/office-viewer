import type { DocumentModel } from '../../../domain/model'
import { documentCustomXmlPartKey } from '../../../domain/document-custom-xml'
import { normalizeDocumentMailMergeConnection, type DocumentMailMergeConnection } from '../model/document-mail-merge-connection'
import { readDocumentMailMergeConnection } from '../../../platform/dom/document-mail-merge-connection'

export function documentMailMergeConnection(model: DocumentModel): DocumentMailMergeConnection | undefined {
  const source = model.metadata.documentMailMergeConnection
  return source === undefined ? undefined : normalizeDocumentMailMergeConnection(source)
}

/** Data is loaded only by an explicit import action. Native database queries
 * require an implementation of their selection semantics before they can run. */
export function documentMailMergeConnectionInput(connection: DocumentMailMergeConnection): { source: File | string; headerSource?: File | string; worksheet?: string } {
  const details = readDocumentMailMergeConnection(connection), dataSource = details.dataSource
  if (!dataSource) throw new Error('原生邮件合并连接没有数据源。')
  let worksheet = details.table
  if (details.query) {
    const query = /^\s*SELECT\s+\*\s+FROM\s+(?:\[([^\]]+)\]|`([^`]+)`|"([^"]+)"|([\w$.-]+))\s*;?\s*$/iu.exec(details.query)
    if (!query) throw new Error('该连接包含筛选或数据库查询，请使用已筛选的数据文件导入。')
    worksheet ??= query.slice(1).find(value => value !== undefined)
  }
  worksheet = worksheet?.replace(/\$$/, '')
  const input = (source: NonNullable<typeof details.dataSource>): File | string => {
    if (source.external) {
      const url = new URL(source.target)
      if (!['http:', 'https:'].includes(url.protocol)) throw new Error('该连接指向本地或数据库文件，请通过“导入数据文件”选择来源。')
      return url.href
    }
    const part = connection.package.parts.find(part => documentCustomXmlPartKey(part.partName) === documentCustomXmlPartKey(source.partName!))!
    const decoded = atob(part.dataBase64), bytes = new Uint8Array(decoded.length)
    for (let index = 0; index < bytes.length; index++) bytes[index] = decoded.charCodeAt(index)
    return new File([bytes], decodeURIComponent(part.partName.split('/').at(-1)!), { type: part.contentType })
  }
  return { source: input(dataSource), headerSource: details.headerSource && input(details.headerSource), worksheet }
}
