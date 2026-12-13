import type { UniverDocumentBody, UniverDocumentColumnGroup } from '../../../api/document-body-types'
import { cloneModel } from '../../../domain/serialization'
import { documentId } from './document-model'
import { DOCUMENT_COLUMN_GROUP_MAX_COLUMNS, DOCUMENT_COLUMN_GROUP_MIN_COLUMNS } from './document-structural-blocks'

const groupOpen = '\x12', columnOpen = '\x13', columnClose = '\x14', groupClose = '\x15'
const markers = new Set([groupOpen, columnOpen, columnClose, groupClose])
export function documentColumnCountValid(count: number): boolean {
  return Number.isSafeInteger(count) && count >= DOCUMENT_COLUMN_GROUP_MIN_COLUMNS && count <= DOCUMENT_COLUMN_GROUP_MAX_COLUMNS
}
export function normalizedDocumentColumnRatio(width: unknown): number {
  return typeof width === 'number' && Number.isFinite(width) && width > 0 ? width : 1
}
export function normalizedDocumentColumnGap(width: unknown): number {
  return typeof width === 'number' && Number.isFinite(width) && width >= 0 ? width : 12
}

export interface DocumentColumnBodyNormalization {
  body: UniverDocumentBody
  removedGroupIds: string[]
  repairedGroupIds: string[]
  /** Deleted UTF-16 token offsets, for host-owned positions outside the body. */
  removedOffsets: number[]
}

/** Map a source boundary by counting only removed code units strictly before it. */
export function rebaseDocumentColumnOffset(offset: number, removed: readonly number[]): number {
  let low = 0, high = removed.length
  while (low < high) {
    const mid = (low + high) >>> 1
    if (removed[mid]! < offset) low = mid + 1
    else high = mid
  }
  return offset - low
}

/** Reserve authored identities first, including later siblings. An absent
 * column has no old identity to rebind. Never rename a stored identity. */
export function reserveDocumentColumnId(ids: Set<string>, value: unknown): void {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || ids.has(value))
    throw new RangeError('多栏组的已有标识无效或冲突，无法安全重绑。')
  ids.add(value)
}

export function missingDocumentColumnId(ids: Set<string>, groupId: string, index: number): string {
  const base = `${groupId}-column-${index + 1}`
  let id = base
  for (let i = 2; ids.has(id); i++) id = `${base}-${i}`
  reserveDocumentColumnId(ids, id)
  return id
}

function repairMetadata(group: UniverDocumentColumnGroup, count: number, ids: Set<string>): boolean {
  const authored = group.columns ?? []
  if (!Array.isArray(authored)) throw new TypeError('多栏组的栏描述必须是数组。')
  let changed = authored.length !== count
  if (group.layout == null) { group.layout = 'fixed'; changed = true }
  if (group.responsive == null) { group.responsive = 'stack'; changed = true }
  const gap = group.gap, width = typeof gap === 'object' && gap !== null ? Reflect.get(gap, 'v') : gap
  if (normalizedDocumentColumnGap(width) !== width || typeof gap === 'number') {
    group.gap = { v: normalizedDocumentColumnGap(width) }
    changed = true
  }
  group.columns = Array.from({ length: count }, (_, index) => {
    const item = authored[index]
    if (item == null) {
      changed = true
      return { columnId: missingDocumentColumnId(ids, group.columnGroupId, index), widthRatio: 1 }
    }
    if (item.columnId == null) {
      item.columnId = missingDocumentColumnId(ids, group.columnGroupId, index)
      changed = true
    }
    const ratio = normalizedDocumentColumnRatio(item.widthRatio)
    if (ratio !== item.widthRatio) { changed = true; item.widthRatio = ratio }
    return item
  })
  return changed
}

/** Explicit pre-decode repair. The strict body reader remains available to callers. */
export function normalizeDocumentColumnGroupBody(input: UniverDocumentBody): DocumentColumnBodyNormalization {
  const stream = input.dataStream
  if (typeof stream !== 'string' || stream.length * 2 > 32 * 1024 * 1024) throw new RangeError('正文流无效或超出公开内容预算。')
  const body = cloneModel(input), removedGroupIds: string[] = [], repairedGroupIds: string[] = [], removedOffsets: number[] = []
  const result = { body, removedGroupIds, repairedGroupIds, removedOffsets }
  if (!body.columnGroups?.length) return result
  const ordered = [...body.columnGroups].sort((left, right) => left.startIndex - right.startIndex)
  const outer: UniverDocumentColumnGroup[] = [], stack: UniverDocumentColumnGroup[] = []
  const removed = new Set<UniverDocumentColumnGroup>(), nested = new Map<number, number>()
  for (const group of ordered) {
    const { startIndex: begin, endIndex: end } = group
    if (!Number.isSafeInteger(begin) || !Number.isSafeInteger(end) || end <= begin || stream[begin] !== groupOpen || stream[end] !== groupClose)
      throw new RangeError('多栏组边界无法安全定位。')
    while (stack.length && stack.at(-1)!.endIndex < begin) stack.pop()
    const parent = stack.at(-1)
    if (!parent) outer.push(group)
    else {
      if (parent.startIndex === begin || parent.endIndex <= end) throw new RangeError('多栏组边界重复或交叉。')
      if (stack.length === 1) nested.set(begin, end)
      removed.add(group)
    }
    stack.push(group)
  }
  const kept = new Map<UniverDocumentColumnGroup, number>()
  for (const group of outer) {
    let open = false, count = 0, malformed = false, nestedEnd = -1
    const tokenOffsets: number[] = [], nestedTokens: number[] = []
    for (let i = group.startIndex; i <= group.endIndex; i++) {
      const token = stream[i]!
      if (!markers.has(token)) continue
      tokenOffsets.push(i)
      if (nested.has(i)) nestedEnd = nested.get(i)!
      if (i <= nestedEnd) { nestedTokens.push(i); continue }
      if (token === columnOpen) { if (open) malformed = true; open = true }
      else if (token === columnClose) { if (!open) malformed = true; open = false; count++ }
    }
    if (open || malformed || !documentColumnCountValid(count)) removed.add(group)
    else kept.set(group, count)
    for (const offset of removed.has(group) ? tokenOffsets : nestedTokens) removedOffsets.push(offset)
  }
  const ids = new Set<string>()
  for (const { paragraphId } of body.paragraphs ?? []) if (paragraphId) ids.add(paragraphId)
  for (const { blockId } of body.blockRanges ?? []) ids.add(blockId)
  for (const { blockId } of body.customBlocks ?? []) ids.add(blockId)
  for (const { tableId } of body.tables ?? []) ids.add(tableId)
  for (const [group, count] of kept) {
    reserveDocumentColumnId(ids, group.columnGroupId)
    if (group.columns != null && !Array.isArray(group.columns)) throw new TypeError('多栏组的栏描述必须是数组。')
    for (const column of group.columns?.slice(0, count) ?? []) {
      if (column?.columnId != null) reserveDocumentColumnId(ids, column.columnId)
    }
  }
  for (const [group, count] of kept) if (repairMetadata(group, count, ids)) repairedGroupIds.push(group.columnGroupId)
  body.columnGroups = body.columnGroups.filter(group => {
    if (!removed.has(group)) return true
    removedGroupIds.push(group.columnGroupId)
    return false
  })
  if (removedOffsets.length || repairedGroupIds.length) body.columnGroups.sort((left, right) => left.startIndex - right.startIndex)
  if (!removedOffsets.length) return result
  const at = (offset: number) => rebaseDocumentColumnOffset(offset, removedOffsets)
  const chunks: string[] = []
  let from = 0
  for (const offset of removedOffsets) {
    if (offset > from) chunks.push(stream.slice(from, offset))
    from = offset + 1
  }
  body.dataStream = chunks.join('') + stream.slice(from)
  if (body.textRuns) body.textRuns = body.textRuns.flatMap(run => {
    const st = at(run.st), ed = at(run.ed)
    return st === ed && run.st !== run.ed ? [] : [{ ...run, st, ed }]
  })
  for (const items of [body.paragraphs, body.customBlocks, body.docxRawCustomBlocks, body.sectionBreaks]) {
    for (const item of items ?? []) if (typeof item.startIndex === 'number') item.startIndex = at(item.startIndex)
  }
  for (const table of body.tables ?? []) {
    table.startIndex = at(table.startIndex); table.endIndex = at(table.endIndex)
  }
  for (const items of [body.blockRanges, body.columnGroups, body.customRanges]) for (const item of items ?? []) {
    item.startIndex = at(item.startIndex); item.endIndex = at(item.endIndex + 1) - 1
    if (item.endIndex < item.startIndex) throw new RangeError('无法在删除多栏标记后保留原有范围。')
  }
  // Source-only ranges are kept by the body writer even when the tree has no matching node.
  for (const name of ['customDecorations', 'docxRawBlocks', 'docxExportExcludedRanges'] as const) {
    const entries = body[name]
    if (!Array.isArray(entries)) continue
    const exclusive = name === 'docxExportExcludedRanges'
    const startKey = exclusive ? 'start' : 'startIndex', endKey = exclusive ? 'end' : 'endIndex'
    for (const item of entries) {
      if (!item || typeof item !== 'object') continue
      const start = item[startKey], end = item[endKey]
      if (typeof start === 'number') item[startKey] = at(start)
      if (typeof end === 'number') item[endKey] = exclusive ? at(end) : at(end + 1) - 1
      if (typeof start === 'number' && typeof end === 'number' && item[endKey] < item[startKey]) {
        throw new RangeError('多栏标记删除后无法保留原生块或文字装饰范围。')
      }
    }
  }
  // Keep ties stable for equal-range nesting and run precedence.
  body.textRuns?.sort((left, right) => left.st - right.st)
  body.sectionBreaks?.sort((left, right) => typeof left.startIndex === 'number' && typeof right.startIndex === 'number'
    ? left.startIndex - right.startIndex : 0)
  for (const name of ['customDecorations', 'docxRawBlocks', 'docxExportExcludedRanges'] as const) {
    const entries = body[name]
    if (!Array.isArray(entries)) continue
    const key = name === 'docxExportExcludedRanges' ? 'start' : 'startIndex'
    if (entries.every(item => item && typeof item[key] === 'number')) entries.sort((left, right) => left[key] - right[key])
  }
  for (const items of [body.paragraphs, body.tables, body.customBlocks, body.docxRawCustomBlocks,
    body.blockRanges, body.customRanges]) items?.sort((left, right) => left.startIndex - right.startIndex)
  if (body.renderedPageBreaks) body.renderedPageBreaks = body.renderedPageBreaks.map(at)
  const office = body.officeStudio
  const breaks = office && typeof office === 'object' ? Reflect.get(office, 'flowBreaks') : undefined
  if (Array.isArray(breaks)) for (const item of breaks) if (typeof item?.startIndex === 'number') item.startIndex = at(item.startIndex)
  if (!body.dataStream.length) {
    body.dataStream = '\r\n'
    body.paragraphs = [{ startIndex: 0, paragraphId: documentId('paragraph') }]
    body.sectionBreaks = [{ startIndex: 1, sectionId: documentId('section') }]
  }
  return result
}
