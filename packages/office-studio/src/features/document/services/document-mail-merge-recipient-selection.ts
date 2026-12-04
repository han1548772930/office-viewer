import type { DocumentMailMergeData, DocumentMailMergeValue } from './document-mail-merge-data'

export interface DocumentMailMergeRecipientSelection {
  hashes: ReadonlyMap<number, boolean>
  packedColumns?: readonly number[]
}

/** MS-OI29500 §3.1.2.2.1.1: Word combines nonzero column hashes over UTF-16
 * code units in source-column order. Only the low 32 bits participate. */
function mix(seed: number, value: number): number {
  const next = (Math.imul(seed, 131) + value) >>> 0
  return next >= 4_294_967_291 ? next - 4_294_967_291 : next
}
function recordHash(record: readonly DocumentMailMergeValue[]): number {
  let hash = 0
  for (const value of record) {
    const text = String(value ?? '')
    let column = 0
    for (let index = 0; index < text.length; index++) {
      const unit = text.charCodeAt(index)
      if (unit === 0) break
      column = mix(column, unit)
    }
    if (column) hash = mix(hash, column)
  }
  return hash
}

export async function applyDocumentMailMergeRecipientSelection(data: DocumentMailMergeData,
  selection: DocumentMailMergeRecipientSelection, check: () => void): Promise<DocumentMailMergeData> {
  check()
  const columns = selection.packedColumns?.filter(column => column < data.fields.length) ?? []
  const omitted = new Set([...selection.hashes].filter(([, active]) => !active).map(([hash]) => hash))
  if (!omitted.size && !columns.length) return data
  const matched = new Map<number, string>()
  const records: DocumentMailMergeData['records'] = []
  for (const [index, record] of data.records.entries()) {
    if (columns.some(column => String(record[column] ?? '') !== '')) {
      throw new Error('唯一字段列含有数据，无法识别为整行哈希。请选择已筛选的数据文件。')
    }
    const hash = recordHash(record)
    if (omitted.has(hash)) {
      const fingerprint = JSON.stringify(record), existing = matched.get(hash)
      if (existing !== undefined && existing !== fingerprint) throw new Error('收件人哈希匹配到不同记录，请选择已筛选的数据文件。')
      matched.set(hash, fingerprint)
    } else records.push(record)
    if (index % 256 === 255) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  }
  if (matched.size !== omitted.size) throw new Error('数据源与文档保存的收件人排除项不匹配，请选择已筛选的数据文件。')
  check()
  return { ...data, records }
}
