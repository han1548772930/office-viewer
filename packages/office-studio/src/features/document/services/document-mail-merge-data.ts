import type { DocumentModel } from '../../../domain/model'
import { browserDocumentCustomXmlRuntime, type DocumentCustomXmlRuntime } from '../../../platform/dom/custom-xml-runtime'
import { normalizeDocumentMailMergeFieldMappings, type DocumentMailMergeFieldMapping } from './document-mail-merge-field-mapping'

export type DocumentMailMergeValue = string | number | boolean | null
export interface DocumentMailMergeData {
  version: 1
  fields: string[]
  records: DocumentMailMergeValue[][]
  name?: string
  /** Aliases imported from Word or assigned by the host, independent of ordinary column names. */
  fieldMappings?: DocumentMailMergeFieldMapping[]
}
export const DOCUMENT_MAIL_MERGE_STORE_ID = '{6563A310-37A3-4DF1-9E41-91F314508D46}'
const namespace = 'urn:office-studio:mail-merge:1'
const partName = 'customXml/office-mail-merge.xml'

/** Recipient rows use the same ordered field names as ONLYOFFICE's mail-merge
 * data grid. An empty scalar stays empty; numeric zero and false stay values. */
export function normalizeDocumentMailMergeData(value: unknown): DocumentMailMergeData {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('邮件合并数据源必须是对象。')
  const source = value as DocumentMailMergeData
  if (source.version !== 1 || !Array.isArray(source.fields) || !source.fields.length || source.fields.length > 512
    || !Array.isArray(source.records) || source.records.length > 100_000) throw new RangeError('邮件合并数据版本、字段或记录数量无效。')
  const fields = source.fields.map(field => {
    if (typeof field !== 'string' || !field.trim() || field.length > 256 || /[\u0000-\u001f]/.test(field)) throw new TypeError('邮件合并字段名不能为空或包含控制字符。')
    return field
  })
  if (new Set(fields.map(field => field.toLocaleLowerCase('en-US'))).size !== fields.length) throw new RangeError('邮件合并字段名重复。')
  if (source.name !== undefined && (typeof source.name !== 'string' || source.name.length > 1024)) throw new TypeError('数据源名称无效。')
  const fieldMappings = normalizeDocumentMailMergeFieldMappings(source.fieldMappings, fields)
  let units = fields.join('').length + (fieldMappings?.reduce((size, entry) => size + entry.name.length + (entry.column?.length ?? 0), 0) ?? 0)
  const records = source.records.map(row => {
    if (!Array.isArray(row) || row.length !== fields.length) throw new RangeError('每条邮件合并记录必须匹配全部字段。')
    return row.map(cell => {
      if (cell !== null && typeof cell !== 'string' && typeof cell !== 'boolean' && (typeof cell !== 'number' || !Number.isFinite(cell))) throw new TypeError('邮件合并单元格必须为文本、有限数字、布尔值或 null。')
      units += String(cell ?? '').length + 8
      if (units > 2_000_000) throw new RangeError('邮件合并数据超过当前文档数据源预算。')
      return cell
    })
  })
  return { version: 1, fields, records, ...(source.name === undefined ? {} : { name: source.name }), ...(fieldMappings ? { fieldMappings } : {}) }
}

export function documentMailMergeDataFromRows(rows: readonly (readonly DocumentMailMergeValue[])[], name?: string): DocumentMailMergeData {
  if (!rows.length) throw new RangeError('邮件合并数据缺少字段标题行。')
  return normalizeDocumentMailMergeData({ version: 1, fields: rows[0]!.map(value => String(value ?? '')), records: rows.slice(1).map(row => [...row]), name })
}

/** A real OPC custom-XML data part survives DOCX, public snapshots and undo.
 * It is an application schema, not an invented Word mailMerge relationship. */
export function setDocumentMailMergeData(model: DocumentModel, value: DocumentMailMergeData | undefined): void {
  const data = value === undefined ? undefined : normalizeDocumentMailMergeData(value)
  const parts = model.customXmlParts ?? [], own = parts.filter(part => part.storeItemID?.toUpperCase() === DOCUMENT_MAIL_MERGE_STORE_ID)
  if (own.length > 1 || parts.some(part => part.partName.toLowerCase() === partName.toLowerCase() && !own.includes(part))) throw new RangeError('邮件合并数据源的部件身份冲突。')
  const next = parts.filter(part => !own.includes(part))
  if (data) {
    const json = JSON.stringify(data).replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;')
    next.push({ ...(own[0] ?? {}), partName: own[0]?.partName ?? partName, storeItemID: DOCUMENT_MAIL_MERGE_STORE_ID,
      xml: `<?xml version="1.0" encoding="UTF-8"?><mailMerge xmlns="${namespace}"><data>${json}</data></mailMerge>`, contentType: 'application/xml' })
  }
  model.customXmlParts = next
}

export function getDocumentMailMergeData(model: DocumentModel, runtime: DocumentCustomXmlRuntime = browserDocumentCustomXmlRuntime): DocumentMailMergeData | undefined {
  const parts = (model.customXmlParts ?? []).filter(part => part.storeItemID?.toUpperCase() === DOCUMENT_MAIL_MERGE_STORE_ID)
  if (!parts.length) return undefined
  if (parts.length > 1) throw new RangeError('邮件合并数据源标识重复。')
  const document = runtime.open(parts[0]!.xml)
  try {
    const node = document.resolve('/m:mailMerge/m:data', `xmlns:m='${namespace}'`)
    if (!node) throw new TypeError('邮件合并数据源的 XML 内容无效。')
    return normalizeDocumentMailMergeData(JSON.parse(node.value))
  } finally { document.dispose() }
}
