import type { DocumentModel } from '../../../domain/model'
import type { DocumentMailMergeImportOptions } from './document-mail-merge-import'
import type { DocumentMailMergeData } from './document-mail-merge-data'
import { documentCustomXmlPartKey } from '../../../domain/document-custom-xml'
import { normalizeDocumentMailMergeConnection, type DocumentMailMergeConnection } from '../model/document-mail-merge-connection'
import { readDocumentMailMergeConnection } from '../../../platform/dom/document-mail-merge-connection'

export function documentMailMergeConnection(model: DocumentModel): DocumentMailMergeConnection | undefined {
  const source = model.metadata.documentMailMergeConnection
  return source === undefined ? undefined : normalizeDocumentMailMergeConnection(source)
}

/** Data is loaded only by an explicit import action. Native database queries
 * require an implementation of their selection semantics before they can run. */
export interface DocumentMailMergeConnectionInput { source: File | string; headerSource?: File | string; worksheet?: string; firstRowHeader?: boolean }

export function documentMailMergeConnectionInput(connection: DocumentMailMergeConnection): DocumentMailMergeConnectionInput {
  const details = readDocumentMailMergeConnection(connection), dataSource = details.dataSource
  if (!dataSource) throw new Error('原生邮件合并连接没有数据源。')
  if (details.hasRecipientSelection) throw new Error('该连接保存了收件人选择，请选择已筛选的数据文件导入。')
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
  return { source: input(dataSource), headerSource: details.headerSource && input(details.headerSource), worksheet, firstRowHeader: details.firstRowHeader }
}

/** Import the header and data under the same cancellation and document guard. */
export async function readDocumentMailMergeConnectionData(connection: DocumentMailMergeConnectionInput, options: DocumentMailMergeImportOptions,
  assertCurrent: () => void, read: (source: File | string, options: DocumentMailMergeImportOptions) => Promise<DocumentMailMergeData>): Promise<DocumentMailMergeData> {
  const check = () => { options.signal?.throwIfAborted(); assertCurrent() }
  check()
  let fields = options.fields
  if (connection.headerSource) {
    fields = (await read(connection.headerSource, { ...options, fields: undefined, worksheet: undefined })).fields
    check()
  } else if (connection.firstRowHeader === false && !fields) {
    throw new Error('该数据源没有首行表头，请提供独立表头或明确的字段名称。')
  }
  const result = await read(connection.source, { ...options, fields, worksheet: options.worksheet ?? connection.worksheet })
  check()
  return result
}
