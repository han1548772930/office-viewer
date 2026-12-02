import type { UniverDocumentData } from './document-snapshot-types'
import type { UniverWorkbookData, UniverWorksheetData, UniverSheetCellData } from '../features/sheet-images/sheet-image-public'
import { cloneModel } from '../domain/serialization'
import { documentFromInput } from './model-utils'
import type { ISnapshotBlockJson, ISnapshotBlockJsonResponse } from './office-conversion-types'

export const SNAPSHOT_JSON_MAX_BYTES = 256 * 1024 * 1024
const BLOCK_ROWS = 512, MAX_ROWS = 1048576, MAX_COLUMNS = 16384
const encoder = new TextEncoder(), decoder = new TextDecoder('utf-8', { fatal: true })
export interface SnapshotJsonCodecOptions { maxBytes?: number }
class Budget {
  private used = 0
  private nodes = 0
  readonly maximum: number
  constructor(options: SnapshotJsonCodecOptions) {
    this.maximum = options.maxBytes ?? SNAPSHOT_JSON_MAX_BYTES
    if (!Number.isSafeInteger(this.maximum) || this.maximum < 1 || this.maximum > SNAPSHOT_JSON_MAX_BYTES) throw new RangeError('快照 JSON 预算无效。')
  }
  bytes(count: number): void {
    if (!Number.isSafeInteger(count) || count < 0 || count > this.maximum - this.used) throw new RangeError('快照全部元数据、资源和单元格块超过累计 UTF-8 预算。')
    this.used += count
  }
  validate(value: unknown): void {
    const ancestors = new Set<object>()
    const visit = (item: unknown, depth: number): void => {
      if (++this.nodes > 20_000_000 || depth > 64) throw new RangeError('快照 JSON 结构超过预算。')
      if (item === null || item === undefined || typeof item === 'string' || typeof item === 'boolean') return
      if (typeof item === 'number' && Number.isFinite(item)) return
      if (!item || typeof item !== 'object' || ancestors.has(item)) throw new TypeError('快照只能包含可保存的 JSON 数据。')
      if (!Array.isArray(item)) record(item, '快照数据')
      else if (Object.getOwnPropertySymbols(item).length || Object.entries(Object.getOwnPropertyDescriptors(item)).some(([key, field]) => key !== 'length' && (!/^(0|[1-9]\d*)$/.test(key) || !('value' in field)))) throw new TypeError('快照数组不能包含访问器或额外属性。')
      ancestors.add(item)
      for (const entry of Object.values(item)) visit(entry, depth + 1)
      ancestors.delete(item)
    }
    visit(value, 0)
  }
  json(value: unknown): string {
    this.validate(value)
    const json = JSON.stringify(value)
    if (json === undefined || json.length > this.maximum) throw new RangeError('快照 JSON 超过预算或不可序列化。')
    return json
  }
}
function record(value: unknown, label: string): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)
    || ![Object.prototype, null].includes(Object.getPrototypeOf(value)) || Object.getOwnPropertySymbols(value).length
    || Object.entries(Object.getOwnPropertyDescriptors(value)).some(([key, field]) => ['__proto__', 'prototype', 'constructor'].includes(key) || !field.enumerable || !('value' in field))) throw new TypeError(label + '必须为无访问器的普通 JSON 对象。')
  return value as Record<string, unknown>
}
function revision(value: unknown): number {
  const result = value ?? 0
  if (typeof result !== 'number' || !Number.isSafeInteger(result) || result < 0) throw new RangeError('快照版本无效。')
  return result
}
function identity(value: unknown, label: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || ['__proto__', 'prototype', 'constructor'].includes(value)) throw new TypeError(label + '身份无效。')
  return value
}
function consistentIdentity(values: unknown[], label: string): string {
  const ids = values.filter(value => value !== undefined).map(value => identity(value, label))
  if (!ids.length || ids.some(value => value !== ids[0])) throw new TypeError(label + '身份与作者元数据不一致。')
  return ids[0]!
}
function consistentRevision(values: unknown[]): number {
  const valuesPresent = values.filter(value => value !== undefined).map(revision)
  if (valuesPresent.some(value => value !== valuesPresent[0])) throw new TypeError('快照版本与作者元数据不一致。')
  return valuesPresent[0] ?? 0
}
function text(value: unknown, fallback: string): string {
  if (value === undefined) return fallback
  if (typeof value !== 'string' || value.length > 65536) throw new TypeError('快照名称无效。')
  return value
}
function dimension(value: unknown, maximum: number): number {
  if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 1 || value > maximum) throw new RangeError('工作表维度无效。')
  return value
}
function index(key: string, maximum: number): number {
  const value = Number(key)
  if (!/^(0|[1-9]\d*)$/.test(key) || !Number.isSafeInteger(value) || value >= maximum) throw new RangeError('单元格坐标越界或不规范。')
  return value
}
function sheetOrder(value: unknown, sheets: Record<string, unknown>): string[] {
  if (!Array.isArray(value) || value.length > MAX_COLUMNS || new Set(value).size !== value.length
    || value.length !== Object.keys(sheets).length) throw new TypeError('工作表顺序与快照不一致。')
  return value.map(item => { const id = identity(item, '工作表'); if (!Object.hasOwn(sheets, id)) throw new TypeError('快照工作表元数据缺失。'); return id })
}
function assertCell(value: unknown): asserts value is UniverSheetCellData {
  const cell = record(value, '单元格')
  if (cell.v !== undefined && cell.v !== null && typeof cell.v !== 'string' && typeof cell.v !== 'boolean'
    && !(typeof cell.v === 'number' && Number.isFinite(cell.v))) throw new TypeError('单元格值必须为可保存的标量。')
  if (cell.f !== undefined && cell.f !== null && typeof cell.f !== 'string') throw new TypeError('单元格公式无效。')
  if (cell.s !== undefined && cell.s !== null && typeof cell.s !== 'string') record(cell.s, '单元格样式')
  if (cell.t !== undefined && cell.t !== null && typeof cell.t !== 'string' && !(typeof cell.t === 'number' && Number.isSafeInteger(cell.t))) throw new TypeError('单元格类型无效。')
  if (cell.p !== undefined && cell.p !== null) {
    const body = record(cell.p, '单元格富文本')
    if (body.body !== undefined && typeof record(body.body, '富文本正文').dataStream !== 'string') throw new TypeError('富文本缺少 UTF-16 正文。')
  }
}
function cellRow(value: unknown, columnCount: number): Record<string, UniverSheetCellData> {
  const result: Record<string, UniverSheetCellData> = {}
  for (const [column, cell] of Object.entries(record(value, '单元格行'))) {
    index(column, columnCount); assertCell(cell); result[column] = cell
  }
  return result
}
function base64(bytes: Uint8Array): string {
  let binary = ''
  for (let start = 0; start < bytes.length; start += 32768) binary += String.fromCharCode(...bytes.subarray(start, start + 32768))
  return btoa(binary)
}
function encode(value: unknown, budget: Budget): string {
  const bytes = encoder.encode(budget.json(value)); budget.bytes(bytes.length)
  return base64(bytes)
}
function decode(value: unknown, label: string, budget: Budget): Record<string, unknown> {
  if (value === undefined) return {}
  let bytes: Uint8Array
  if (typeof value === 'string') {
    if (value.length > Math.ceil(budget.maximum / 3) * 4 || !/^(?:[A-Za-z0-9+/]{4})*(?:[A-Za-z0-9+/]{2}==|[A-Za-z0-9+/]{3}=)?$/.test(value)) throw new TypeError(label + '不是有效的 base64 JSON。')
    const binary = atob(value); bytes = Uint8Array.from(binary, character => character.charCodeAt(0))
  } else if (value instanceof Uint8Array) bytes = value
  else throw new TypeError(label + '编码无效。')
  budget.bytes(bytes.length)
  let decoded: unknown
  try { decoded = JSON.parse(decoder.decode(bytes)) }
  catch (error) { throw new TypeError(label + '不是有效的 UTF-8 JSON。', { cause: error }) }
  const result = record(decoded, label); budget.validate(result)
  return result
}
function resources(value: unknown, budget: Budget): Array<{ name: string; data: string }> {
  if (value === undefined) return []
  if (!Array.isArray(value) || value.length > 100_000) throw new TypeError('快照资源无效。')
  const result = value.map(item => {
    const resource = record(item, '资源'), name = identity(resource.name, '资源')
    if (typeof resource.data !== 'string') throw new TypeError('快照资源数据无效。')
    return { name, data: resource.data }
  })
  if (new Set(result.map(item => item.name)).size !== result.length) throw new TypeError('快照资源身份重复。')
  budget.bytes(encoder.encode(budget.json(result)).length)
  return result
}

export function workbookDataToSnapshotJson(data: UniverWorkbookData, options: SnapshotJsonCodecOptions = {}): ISnapshotBlockJson {
  const budget = new Budget(options)
  budget.validate(data); record(data, '工作簿'); const source = cloneModel(data), id = identity(source.id, '工作簿'), rev = revision(source.rev)
  const sheets = record(source.sheets, '工作表'), order = sheetOrder(source.sheetOrder ?? Object.keys(sheets), sheets)
  const meta: ISnapshotBlockJson['snapshot']['workbook'] = { unitID: id, rev, creator: '', name: text(source.name, '工作簿'),
    sheetOrder: order, sheets: {}, resources: resources(source.resources, budget), blockMeta: {}, originalMeta: '' }
  const sheetBlocks: ISnapshotBlockJson['sheetBlocks'] = {}
  for (const sheetId of order) {
    const sheet = record(sheets[sheetId], '工作表'), cells = record(sheet.cellData ?? {}, '单元格矩阵')
    consistentIdentity([sheetId, sheet.id], '工作表')
    const { cellData: _cells, ...author } = sheet
    const rowCount = dimension(sheet.rowCount, MAX_ROWS), columnCount = dimension(sheet.columnCount, MAX_COLUMNS)
    meta.sheets![sheetId] = { id: sheetId, name: text(sheet.name, sheetId), rowCount, columnCount, originalMeta: encode(author, budget) }
    const groups = new Map<number, Record<string, Record<string, UniverSheetCellData>>>()
    for (const [row, raw] of Object.entries(cells)) {
      const rowIndex = index(row, rowCount), start = Math.floor(rowIndex / BLOCK_ROWS) * BLOCK_ROWS, group = groups.get(start) ?? {}
      group[row] = cellRow(raw, columnCount); groups.set(start, group)
    }
    const ids: string[] = []
    for (const [startRow, values] of [...groups].sort(([left], [right]) => left - right)) {
      const blockId = sheetId + ':' + startRow
      sheetBlocks[blockId] = { id: blockId, startRow, endRow: Math.min(rowCount - 1, startRow + BLOCK_ROWS - 1), data: encode(values, budget) }; ids.push(blockId)
    }
    meta.blockMeta![sheetId] = { sheetID: sheetId, blocks: ids }
  }
  const { sheets: _sheets, resources: _resources, ...author } = source
  meta.originalMeta = encode(author, budget)
  return { snapshot: { unitID: id, type: 2, rev, workbook: meta, doc: {} }, sheetBlocks }
}

export function snapshotJsonToWorkbookData(input: ISnapshotBlockJsonResponse, options: SnapshotJsonCodecOptions = {}): UniverWorkbookData {
  const budget = new Budget(options); record(input, '快照'); record(input.snapshot, '快照头')
  if (input.snapshot.type !== undefined && input.snapshot.type !== 2) throw new TypeError('快照类型不是工作簿。')
  const meta = input.snapshot.workbook
  if (!meta) throw new TypeError('快照缺少工作簿元数据。')
  record(meta, '工作簿元数据')
  const author = decode(meta.originalMeta, '工作簿元数据', budget), id = consistentIdentity([meta.unitID, input.snapshot.unitID, author.id], '工作簿')
  const rev = consistentRevision([meta.rev, input.snapshot.rev, author.rev]), sheets: Record<string, UniverWorksheetData> = {},
    source = record(meta.sheets ?? {}, '工作表元数据'), blocks = record(input.sheetBlocks ?? {}, '单元格块'), ownership = record(meta.blockMeta ?? {}, '块归属')
  const order = sheetOrder(meta.sheetOrder ?? author.sheetOrder ?? Object.keys(source), source), usedBlocks = new Set<string>()
  if (Object.keys(ownership).some(key => !Object.hasOwn(source, key))) throw new TypeError('单元格块归属于不存在的工作表。')
  for (const sheetId of order) {
    const sheet = record(source[sheetId], '工作表元数据'), properties = decode(sheet.originalMeta, '工作表作者元数据', budget)
    consistentIdentity([sheetId, sheet.id, properties.id], '工作表')
    const rowCount = dimension(sheet.rowCount ?? properties.rowCount, MAX_ROWS), columnCount = dimension(sheet.columnCount ?? properties.columnCount, MAX_COLUMNS),
      cellData: UniverWorksheetData['cellData'] = {}, owner = record(ownership[sheetId] ?? { sheetID: sheetId, blocks: [] }, '工作表块归属')
    consistentIdentity([sheetId, owner.sheetID], '工作表块归属')
    if (!Array.isArray(owner.blocks) || owner.blocks.length > 100_000) throw new TypeError('工作表块引用无效。')
    const intervals: Array<[number, number]> = []
    for (const rawId of owner.blocks) {
      const blockId = identity(rawId, '单元格块')
      if (usedBlocks.has(blockId)) throw new TypeError('快照重复引用单元格块。')
      if (!Object.hasOwn(blocks, blockId)) throw new TypeError('快照单元格块缺失。')
      const block = record(blocks[blockId], '单元格块'); consistentIdentity([blockId, block.id], '单元格块'); usedBlocks.add(blockId)
      const startRow = block.startRow ?? 0, endRow = block.endRow ?? rowCount - 1
      if (typeof startRow !== 'number' || !Number.isSafeInteger(startRow) || startRow < 0 || typeof endRow !== 'number'
        || !Number.isSafeInteger(endRow) || endRow < startRow || endRow >= rowCount) throw new RangeError('单元格块范围无效。')
      intervals.push([startRow, endRow])
      const matrix = decode(block.data, '单元格块', budget)
      for (const [row, values] of Object.entries(matrix)) {
        const rowIndex = index(row, rowCount)
        if (rowIndex < startRow || rowIndex > endRow || Object.hasOwn(cellData, row)) throw new RangeError('单元格块行重复或越界。')
        cellData[row] = cellRow(values, columnCount)
      }
    }
    intervals.sort((a, b) => a[0] - b[0])
    if (intervals.some((interval, at) => at > 0 && interval[0] <= intervals[at - 1]![1])) throw new RangeError('单元格块范围重叠。')
    sheets[sheetId] = { ...properties, id: sheetId, name: text(sheet.name ?? properties.name, sheetId), rowCount, columnCount, cellData }
  }
  if (Object.keys(blocks).some(blockId => !usedBlocks.has(blockId))) throw new TypeError('快照包含未归属工作表的单元格块。')
  return { ...author, id, name: text(meta.name ?? author.name, '工作簿'), rev, sheetOrder: order, sheets, resources: resources(meta.resources ?? author.resources, budget) }
}

function assertDocumentData(value: unknown): asserts value is UniverDocumentData {
  const data = record(value, '文档'), body = record(data.body, '文档正文')
  if (typeof body.dataStream !== 'string') throw new TypeError('文档快照缺少 UTF-16 正文。')
  record(data.documentStyle, '文档样式')
  documentFromInput(data)
}
export function documentDataToSnapshotJson(data: UniverDocumentData, options: SnapshotJsonCodecOptions = {}): ISnapshotBlockJson {
  const budget = new Budget(options); budget.validate(data); assertDocumentData(data)
  const source = cloneModel(data), id = identity(source.id, '文档'), rev = revision(source.rev), { resources: items, ...author } = source
  return { snapshot: { unitID: id, type: 1, rev, workbook: {}, doc: { unitID: id, rev, creator: '',
    name: text(source.title ?? source.name, '文档'), resources: resources(items, budget), originalMeta: encode(author, budget) } }, sheetBlocks: {} }
}
export function snapshotJsonToDocumentData(input: ISnapshotBlockJsonResponse, options: SnapshotJsonCodecOptions = {}): UniverDocumentData {
  const budget = new Budget(options); record(input, '快照'); record(input.snapshot, '快照头')
  if (input.snapshot.type !== undefined && input.snapshot.type !== 1) throw new TypeError('快照类型不是文档。')
  if (!input.snapshot.doc || Object.keys(record(input.sheetBlocks ?? {}, '单元格块')).length) throw new TypeError('文档快照缺少元数据或包含错误类型的单元格块。')
  const meta = input.snapshot.doc; record(meta, '文档元数据')
  const author = decode(meta.originalMeta, '文档元数据', budget), candidate = { ...author,
    id: consistentIdentity([meta.unitID, input.snapshot.unitID, author.id], '文档'), title: text(meta.name ?? author.title ?? author.name, '文档'),
    rev: consistentRevision([meta.rev, input.snapshot.rev, author.rev]), resources: resources(meta.resources ?? author.resources, budget) }
  assertDocumentData(candidate)
  return candidate
}
