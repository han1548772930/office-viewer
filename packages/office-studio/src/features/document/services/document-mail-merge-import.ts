import type { OfficeComputeClient } from '../../../compute/client'
import { textToColumnsMemory, type TextToColumnsParams } from '../../../compute/text-to-columns-protocol'
import { readSheetTextImportSource, sheetTextImportSettings } from '../../sheet-workbench/sheet-text-import'
import { sheetTextToColumnsDelimiters, SheetSplitDelimiterType } from '../../sheet-workbench/sheet-text-to-columns'
import { documentMailMergeDataFromRows, normalizeDocumentMailMergeData, type DocumentMailMergeData } from './document-mail-merge-data'
import { createOfficeParserClient, type OfficeParserClient } from '../../../services/wasmAdapter'
import type { WorkbookModel } from '../../../domain/model'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../../sheet-protection/range-protection'
import { resolveSheetCellStyle } from '../../sheet-workbench/sheet-style-inheritance'
import { formatSheetValue } from '../../sheet-workbench/sheet-number-format'

export interface DocumentMailMergeImportOptions {
  encoding?: string; delimiter?: ',' | '\t' | ';'; signal?: AbortSignal; name?: string; worksheet?: string; locale?: string
  /** Explicit header source: every row in this source is a recipient record. */
  fields?: readonly string[]
}

async function fetchRecipientWorkbook(url: URL, signal: AbortSignal | undefined, check: () => void): Promise<File> {
  if (!['http:', 'https:'].includes(url.protocol)) throw new TypeError('收件人工作簿 URL 必须使用 HTTP 或 HTTPS。')
  const response = await fetch(url, { signal })
  if (!response.ok || !response.body) {
    await response.body?.cancel().catch(() => {})
    throw new Error(`无法读取收件人工作簿：HTTP ${response.status}`)
  }
  const maximum = 32 * 1024 * 1024, reader = response.body.getReader(), chunks: Uint8Array<ArrayBuffer>[] = []
  let bytes = 0
  try {
    check()
    const declared = Number(response.headers.get('Content-Length'))
    if (Number.isFinite(declared) && declared > maximum) throw new RangeError('收件人工作簿超过 32 MiB 文件预算。')
    while (true) {
      check(); const next = await reader.read(); check()
      if (next.done) break
      bytes += next.value.byteLength
      if (bytes > maximum) throw new RangeError('收件人工作簿超过 32 MiB 文件预算。')
      chunks.push(next.value as Uint8Array<ArrayBuffer>)
    }
    return new File(chunks, decodeURIComponent(url.pathname.split('/').at(-1)!), { type: response.headers.get('Content-Type') ?? '' })
  } finally { await reader.cancel().catch(() => {}); reader.releaseLock() }
}

/** A spreadsheet's displayed values retain date, currency and leading-zero
 * formats. Explicit field names leave the first populated row in the data and
 * reserve space for trailing blank columns. Only used cells are read. */
export async function documentMailMergeDataFromWorkbook(workbook: WorkbookModel, options: DocumentMailMergeImportOptions,
  userId: string, assertCurrent: () => void): Promise<DocumentMailMergeData> {
  const check = () => { options.signal?.throwIfAborted(); assertCurrent() }
  check()
  const sheet = options.worksheet === undefined ? workbook.sheets.find(sheet => sheet.id === workbook.activeSheetId) ?? workbook.sheets[0]
    : workbook.sheets.find(sheet => sheet.id === options.worksheet || sheet.name === options.worksheet)
  if (!sheet) throw new RangeError('邮件合并来源工作表不存在。')
  if (!canViewWorksheetProtection(sheet, userId)) throw new Error('没有查看收件人工作表的权限。')
  let startRow = Infinity, startCol = Infinity, endRow = -1, endCol = -1, visited = 0
  for (const key in sheet.cells) {
    const cell = sheet.cells[key]!
    if (cell.value !== null && cell.value !== '' || cell.formula || cell.display) {
      startRow = Math.min(startRow, cell.row); endRow = Math.max(endRow, cell.row)
      startCol = Math.min(startCol, cell.col); endCol = Math.max(endCol, cell.col)
    }
    if (++visited % 4096 === 0) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  }
  if (endRow < 0) throw new RangeError('收件人工作表没有数据。')
  const height = endRow - startRow + 1, usedWidth = endCol - startCol + 1
  const fields = options.fields && normalizeDocumentMailMergeData({ version: 1, fields: options.fields, records: [] }).fields
  const width = fields?.length ?? usedWidth
  if (usedWidth > width) throw new RangeError('收件人工作表的列数超过独立表头。')
  if (height > (fields ? 100_000 : 100_001) || width > 512 || width * height > 2_000_000) throw new RangeError('收件人工作表的有效数据范围超过导入预算。')
  if (!canViewProtectedRanges(sheet, [{ startRow, endRow, startCol, endCol }], userId)) throw new Error('收件人数据包含不可读取的受保护范围。')
  const rows: string[][] = []
  let units = 0
  for (let row = startRow; row <= endRow; row++) {
    const values: string[] = []
    for (let offset = 0; offset < width; offset++) {
      const column = startCol + offset
      const cell = column > endCol ? undefined : sheet.cells[`${row}:${column}`]
      const style = cell && resolveSheetCellStyle(sheet, row, column, cell, workbook)
      const value = !cell ? '' : cell.value === null ? cell.formula ? cell.display : ''
        : formatSheetValue(cell.value, style!.numberFormat, workbook.date1904, options.locale) ?? cell.display ?? String(cell.value)
      units += value.length + 8
      if (units > 2_000_000) throw new RangeError('收件人数据超过文档数据源预算。')
      values.push(value)
    }
    rows.push(values)
    if ((row - startRow) % 128 === 127) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  }
  check(); return documentMailMergeDataFromRows(fields ? [fields, ...rows] : rows, options.name ?? `${workbook.name} / ${sheet.name}`)
}

/** CSV/TSV is decoded through the shared streaming reader and parsed by the
 * existing Rust textToColumns Worker domain, preserving quoted newlines. */
export async function importDocumentMailMergeData(source: Blob | string, client: OfficeComputeClient,
  unitId: string, revision: number, options: DocumentMailMergeImportOptions, assertCurrent: () => void, userId: string,
  parserFactory: () => OfficeParserClient = createOfficeParserClient): Promise<DocumentMailMergeData> {
  const check = () => { options.signal?.throwIfAborted(); assertCurrent() }
  check()
  if (options.fields) normalizeDocumentMailMergeData({ version: 1, fields: options.fields, records: [] })
  if (typeof source === 'string') {
    const url = new URL(source)
    if (/\.(?:xlsx|xls|xlsm|xlsb|ods)$/i.test(url.pathname)) source = await fetchRecipientWorkbook(url, options.signal, check)
  }
  if (source instanceof File && /\.(?:xlsx|xls|xlsm|xlsb|ods)$/i.test(source.name)) {
    if (source.size > 32 * 1024 * 1024) throw new RangeError('收件人工作簿超过 32 MiB 文件预算。')
    const parser = parserFactory()
    try {
      const result = await parser.parse(source, { signal: options.signal, unitId, baseRevision: revision, isCurrent: () => { check(); return true } })
      check()
      if (result.kind !== 'workbook') throw new TypeError('收件人来源必须是工作簿。')
      return await documentMailMergeDataFromWorkbook(result.model, options, userId, check)
    } finally { parser.dispose() }
  }
  const text = await readSheetTextImportSource(source, { encoding: options.encoding, signal: options.signal, maxBytes: 4 * 1024 * 1024, assertCurrent: check })
  if (options.delimiter !== undefined && ![',', '\t', ';'].includes(options.delimiter)) throw new TypeError('邮件合并分隔符无效。')
  const prepared = sheetTextImportSettings(text, options.delimiter === undefined ? {} : { delimiter: options.delimiter === ','
    ? SheetSplitDelimiterType.Comma : options.delimiter === ';' ? SheetSplitDelimiterType.Semicolon : SheetSplitDelimiterType.Tab })
  const params: TextToColumnsParams = { sourceRows: 1, textUnits: prepared.text.length,
    delimiters: sheetTextToColumnsDelimiters(prepared.settings).map(value => value.charCodeAt(0)), qualifier: 34,
    collapse: false, maxColumns: 512, maxOutputCells: 2_000_000, recordRows: 100_001 }
  if (textToColumnsMemory(params).estimatedPeakBytes + prepared.text.length * 2 > client.memoryBudgetBytes) throw new RangeError('邮件合并导入超出计算内存预算。')
  const units = new Uint32Array(params.textUnits)
  for (let index = 0; index < units.length; index++) {
    units[index] = prepared.text.charCodeAt(index)
    if (index % 65536 === 65535) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  }
  check()
  const result = await client.submit({ kind: 'textToColumns', text: units, offsets: new Uint32Array([0, units.length]), params },
    { documentId: unitId, modelRevision: revision, ownership: 'transfer', priority: 'interactive', signal: options.signal }).promise
  check()
  if (result.output.kind !== 'textToColumns' || result.documentId !== unitId || result.modelRevision !== revision) throw new Error('邮件合并导入结果已过期。')
  const output = result.output, rows: string[][] = []
  let width = options.fields?.length ?? 0
  for (let row = 0; row < output.rows.length - 1; row++) {
    const values: string[] = []
    for (let column = output.rows[row]!; column < output.rows[row + 1]!; column++) {
      let value = ''
      for (let start = output.fields[column]!; start < output.fields[column + 1]!; start += 4096) {
        value += String.fromCharCode(...output.text.subarray(start, Math.min(start + 4096, output.fields[column + 1]!)))
      }
      values.push(value)
    }
    if (row === 0 && !options.fields) width = values.length
    if (values.length > width) throw new RangeError('数据记录的列数超过标题字段数。')
    while (values.length < width) values.push('')
    rows.push(values)
    if (row % 128 === 127) { await new Promise<void>(resolve => setTimeout(resolve, 0)); check() }
  }
  check()
  return documentMailMergeDataFromRows(options.fields ? [[...options.fields], ...rows] : rows, options.name)
}
