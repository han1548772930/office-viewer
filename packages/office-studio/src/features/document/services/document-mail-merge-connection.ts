import type { DocumentModel } from '../../../domain/model'
import type { DocumentMailMergeImportOptions } from './document-mail-merge-import'
import type { DocumentMailMergeData } from './document-mail-merge-data'
import { documentCustomXmlPartKey } from '../../../domain/document-custom-xml'
import { normalizeDocumentMailMergeConnection, type DocumentMailMergeConnection } from '../model/document-mail-merge-connection'
import { readDocumentMailMergeConnection } from '../../../platform/dom/document-mail-merge-connection'
import { decodeDocumentMailMergePart, readDocumentMailMergeRecipientSelection } from '../../../platform/dom/document-mail-merge-recipient-selection'
import { applyDocumentMailMergeRecipientSelection, type DocumentMailMergeRecipientSelection } from './document-mail-merge-recipient-selection'
import { bindDocumentMailMergeFieldMappings, type DocumentMailMergeNativeFieldMapping } from './document-mail-merge-field-mapping'
import { applyDocumentMailMergeQuery, parseDocumentMailMergeQuery, type DocumentMailMergeQuery } from './document-mail-merge-query'

export function documentMailMergeConnection(model: DocumentModel): DocumentMailMergeConnection | undefined {
  const source = model.metadata?.documentMailMergeConnection
  return source === undefined ? undefined : normalizeDocumentMailMergeConnection(source)
}

/** Data is loaded only by an explicit import action. File queries operate on
 * that source; arbitrary database connections are never executed implicitly. */
export interface DocumentMailMergeConnectionInput {
  source: File | string; headerSource?: File | string; worksheet?: string; firstRowHeader?: boolean
  recipientSelection?: DocumentMailMergeRecipientSelection
  fieldMappings?: DocumentMailMergeNativeFieldMapping[]
  query?: DocumentMailMergeQuery
}

export function documentMailMergeConnectionInput(connection: DocumentMailMergeConnection): DocumentMailMergeConnectionInput {
  const details = readDocumentMailMergeConnection(connection), dataSource = details.dataSource
  if (!dataSource) throw new Error('原生邮件合并连接没有数据源。')
  let worksheet = details.table
  const query = details.query ? parseDocumentMailMergeQuery(details.query) : undefined
  if (query) worksheet = query.table
  worksheet = worksheet?.replace(/\$$/, '')
  const inputPart = (name: string) => connection.package.parts.find(part => documentCustomXmlPartKey(part.partName) === documentCustomXmlPartKey(name))!
  const input = (source: NonNullable<typeof details.dataSource>): File | string => {
    if (source.external) {
      const url = new URL(source.target)
      if (!['http:', 'https:'].includes(url.protocol)) throw new Error('该连接指向本地或数据库文件，请通过“导入数据文件”选择来源。')
      return url.href
    }
    const part = inputPart(source.partName!)
    return new File([decodeDocumentMailMergePart(part.dataBase64)], decodeURIComponent(part.partName.split('/').at(-1)!), { type: part.contentType })
  }
  const recipientSelection = details.recipientSelection && readDocumentMailMergeRecipientSelection(inputPart(details.recipientSelection.partName).dataBase64)
  return { source: input(dataSource), headerSource: details.headerSource && input(details.headerSource), worksheet,
    firstRowHeader: details.firstRowHeader, recipientSelection, fieldMappings: details.fieldMappings, query }
}

/** Import the header and data under the same cancellation and document guard. */
export async function readDocumentMailMergeConnectionData(connection: DocumentMailMergeConnectionInput, options: DocumentMailMergeImportOptions,
  assertCurrent: () => void, read: (source: File | string, options: DocumentMailMergeImportOptions) => Promise<DocumentMailMergeData>,
  queryData: typeof applyDocumentMailMergeQuery = applyDocumentMailMergeQuery): Promise<DocumentMailMergeData> {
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
  const fieldMappings = connection.fieldMappings && bindDocumentMailMergeFieldMappings(connection.fieldMappings, result.fields)
  const selected = connection.query ? await queryData(result, connection.query, check) : result
  check()
  const bound = fieldMappings ? { ...selected, fieldMappings } : selected
  return connection.recipientSelection ? applyDocumentMailMergeRecipientSelection(bound, connection.recipientSelection, check) : bound
}
