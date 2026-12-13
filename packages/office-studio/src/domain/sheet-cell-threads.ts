import type { CellRange, SpreadsheetSheet } from './model.ts'
import { validSheetNoteCell } from './sheet-cell-notes.ts'
import { equivalentModelData } from '../platform/commands/model-equivalence.ts'

export interface SheetCellThreadPerson { id: string; displayName: string; userId?: string; providerId?: string }
export interface SheetCellThreadMention { id: string; person: SheetCellThreadPerson; start: number; length: number }
export interface SheetCellThreadMessage {
  id: string
  author: SheetCellThreadPerson
  text: string
  date?: string
  mentions?: SheetCellThreadMention[]
}
export interface SheetCellThread { row: number; col: number; resolved: boolean; root: SheetCellThreadMessage; replies?: SheetCellThreadMessage[] }
export const SHEET_CELL_THREAD_TEXT_LIMIT = 32_767
export const SHEET_CELL_THREAD_MESSAGE_LIMIT = 100_000
export const SHEET_CELL_THREAD_BYTE_LIMIT = 64 * 1024 * 1024
const peopleBytes = new TextEncoder()
const guid = /^(?:\{([\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12})\}|([\da-f]{8}(?:-[\da-f]{4}){3}-[\da-f]{12}))$/i
const dateTime = /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:Z|[+-]\d{2}:\d{2})?$/

export function normalizeSheetThreadId(value: unknown): string {
  const parsed = typeof value === 'string' ? guid.exec(value) : null
  if (!parsed || !parsed[1] && !parsed[2]) throw new TypeError('单元格评论 GUID 无效。')
  return `{${(parsed[1] ?? parsed[2])!.toUpperCase()}}`
}
export const newSheetThreadId = (): string => normalizeSheetThreadId(crypto.randomUUID())
export function sheetThreadMessages(thread: SheetCellThread): SheetCellThreadMessage[] { return [thread.root, ...(thread.replies ?? [])] }
export interface SheetCellCommentPoint { row: number; col: number }
export interface SheetThreadWriteScope extends SheetCellCommentPoint { sheetId: string; rootId?: string; range?: CellRange }

export function sheetCellCommentsInRange<T extends SheetCellCommentPoint>(comments: readonly T[] | undefined, range: CellRange): T[] {
  return (comments ?? []).filter(item => item.row >= range.startRow && item.row <= range.endRow && item.col >= range.startCol && item.col <= range.endCol)
}

/** The selected physical anchor wins; the same merged cell may contain other authored anchors. */
export function sheetCellCommentAt<T extends SheetCellCommentPoint>(comments: readonly T[] | undefined, point: SheetCellCommentPoint, range: CellRange): T | undefined {
  return comments?.find(item => item.row === point.row && item.col === point.col)
    ?? comments?.find(item => item.row === range.startRow && item.col === range.startCol)
    ?? comments?.find(item => item.row >= range.startRow && item.row <= range.endRow && item.col >= range.startCol && item.col <= range.endCol)
}

// The native reader reserves fixed metadata and a canonical, braced GUID.
const messageBytes = 200, mentionBytes = 150
const personBytes = (person: SheetCellThreadPerson) => 110 + 38 + peopleBytes.encode(person.displayName).length
  + peopleBytes.encode(person.userId ?? '').length + peopleBytes.encode(person.providerId ?? '').length

export function measureSheetCellThread(thread: SheetCellThread): { bytes: number; messages: number } {
  let bytes = 0
  for (const message of sheetThreadMessages(thread)) {
    bytes += messageBytes + peopleBytes.encode(message.text).length + personBytes(message.author)
    for (const mention of message.mentions ?? []) bytes += mentionBytes + personBytes(mention.person)
  }
  return { bytes, messages: 1 + (thread.replies?.length ?? 0) }
}

function object(value: unknown): Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('单元格评论记录无效。')
  return value as Record<string, unknown>
}
function personAttribute(value: unknown): string {
  if (typeof value !== 'string' || value.length > 4096 || value.length > 1024 && peopleBytes.encode(value).length > 4096) {
    throw new TypeError('单元格评论的人员信息无效。')
  }
  return value
}
function utf16Boundary(text: string, point: number): boolean {
  const code = text.charCodeAt(point)
  return Number.isSafeInteger(point) && point >= 0 && point <= text.length && !(code >= 0xdc00 && code <= 0xdfff)
}

/** Retain native mention IDs outside the contiguous edited span, shifting a trailing span by UTF-16 units. */
export function retainSheetThreadMentions(previous: string, next: string, mentions?: SheetCellThreadMention[]): SheetCellThreadMention[] | undefined {
  if (!mentions?.length || previous === next) return mentions
  let start = 0, oldEnd = previous.length, newEnd = next.length
  while (start < oldEnd && start < newEnd && previous[start] === next[start]) start++
  while (oldEnd > start && newEnd > start && previous[oldEnd - 1] === next[newEnd - 1]) { oldEnd--; newEnd-- }
  const kept = mentions.flatMap(mention => {
    const end = mention.start + mention.length
    if (end <= start && utf16Boundary(next, mention.start) && utf16Boundary(next, end)) return [mention]
    const shifted = mention.start + newEnd - oldEnd
    return mention.start >= oldEnd && utf16Boundary(next, shifted) && utf16Boundary(next, shifted + mention.length)
      ? [{ ...mention, start: shifted }] : []
  })
  return kept.length ? kept : undefined
}
function normalizePerson(value: unknown): SheetCellThreadPerson {
  const person = object(value)
  return { id: normalizeSheetThreadId(person.id), displayName: personAttribute(person.displayName),
    ...(person.userId === undefined ? {} : { userId: personAttribute(person.userId) }),
    ...(person.providerId === undefined ? {} : { providerId: personAttribute(person.providerId) }) }
}
/** Unused native identities survive a save, without becoming local authors or collaborators. */
export function normalizeNativeThreadPeople(value: unknown): SheetCellThreadPerson[] {
  if (value === undefined) return []
  if (!Array.isArray(value) || value.length > SHEET_CELL_THREAD_MESSAGE_LIMIT) throw new TypeError('工作簿评论人员目录无效。')
  let bytes = 0
  const ids = new Set<string>(), result: SheetCellThreadPerson[] = []
  for (const entry of value) {
    if (Object.keys(object(entry)).some(key => !['id', 'displayName', 'userId', 'providerId'].includes(key))) {
      throw new TypeError('工作簿评论人员目录字段无效。')
    }
    const person = normalizePerson(entry)
    if (ids.has(person.id)) throw new TypeError('工作簿评论人员目录 GUID 重复。')
    bytes += personBytes(person)
    if (bytes > SHEET_CELL_THREAD_BYTE_LIMIT) throw new RangeError('工作簿评论人员目录超出内容上限。')
    ids.add(person.id); result.push(person)
  }
  return result
}
function normalizeMessage(value: unknown): SheetCellThreadMessage {
  const message = object(value), { text, date } = message
  if (typeof text !== 'string' || text.length > SHEET_CELL_THREAD_TEXT_LIMIT
    || date !== undefined && (typeof date !== 'string' || date.length > 48 || !dateTime.test(date))) throw new TypeError('单元格评论内容或日期无效。')
  let mentions: SheetCellThreadMention[] | undefined
  if (message.mentions !== undefined) {
    if (!Array.isArray(message.mentions) || message.mentions.length > SHEET_CELL_THREAD_TEXT_LIMIT) throw new TypeError('单元格评论提及列表无效。')
    const ids = new Set<string>()
    mentions = message.mentions.map((input: unknown) => {
      const mention = object(input), id = normalizeSheetThreadId(mention.id), { start, length } = mention
      if (ids.has(id) || typeof start !== 'number' || typeof length !== 'number' || !Number.isSafeInteger(length) || length < 1
        || !utf16Boundary(text, start) || !utf16Boundary(text, start + length)) throw new RangeError('单元格评论提及的标识或文字范围无效。')
      ids.add(id)
      return { id, person: normalizePerson(mention.person), start, length }
    })
  }
  return { id: normalizeSheetThreadId(message.id), author: normalizePerson(message.author), text,
    ...(date === undefined ? {} : { date }), ...(mentions?.length ? { mentions } : {}) }
}

/** Normalize file/snapshot data before exposing it to the workbench. */
export function normalizeSheetCellThreads(value: unknown): SheetCellThread[] {
  if (!Array.isArray(value) || value.length > SHEET_CELL_THREAD_MESSAGE_LIMIT) throw new TypeError('单元格评论列表无效。')
  let count = 0
  const records = value.map((input: unknown): SheetCellThread => {
    const thread = object(input), { row, col, resolved, replies } = thread
    if (typeof row !== 'number' || typeof col !== 'number' || !validSheetNoteCell(row, col)
      || resolved !== undefined && typeof resolved !== 'boolean' || replies !== undefined && !Array.isArray(replies)) throw new TypeError('单元格评论锚点或状态无效。')
    const items = (replies ?? []) as unknown[]
    if ((count += 1 + items.length) > SHEET_CELL_THREAD_MESSAGE_LIMIT) throw new RangeError('单元格评论消息数量超出上限。')
    return { row, col, resolved: resolved === true, root: normalizeMessage(thread.root), ...(items.length ? { replies: items.map(normalizeMessage) } : {}) }
  }).sort((a, b) => a.row - b.row || a.col - b.col)
  assertWorkbookCellThreadBudget([{ cellThreads: records }])
  return records
}

/** The native compatibility carrier has joint occupancy with a legacy Note. */
export function assertWorkbookCellThreadBudget(sheets: readonly Pick<SpreadsheetSheet, 'cellNotes' | 'cellThreads' | 'metadata'>[], nativePeople?: unknown): void {
  measureWorkbookCellThreads(sheets, nativePeople)
}

export function measureWorkbookCellThreads(sheets: readonly Pick<SpreadsheetSheet, 'cellNotes' | 'cellThreads' | 'metadata'>[], nativePeople?: unknown) {
  let bytes = 0
  const messageIds = new Set<string>(), people = new Map<string, SheetCellThreadPerson>()
  for (const person of normalizeNativeThreadPeople(nativePeople)) {
    people.set(person.id, person)
    bytes += personBytes(person)
  }
  const countPerson = (person: SheetCellThreadPerson) => {
    const prior = people.get(person.id)
    if (prior && !equivalentModelData(prior, person)) throw new TypeError('同一人员 GUID 对应了不同的人员信息。')
    const size = personBytes(person)
    if (!prior) {
      if (people.size >= SHEET_CELL_THREAD_MESSAGE_LIMIT) throw new RangeError('工作簿单元格评论人员数量超出上限。')
      people.set(person.id, person)
      bytes += size // one directory entry for the whole workbook
    }
    bytes += size // one projected copy per author or mention
  }
  for (const sheet of sheets) {
    if (!sheet.cellThreads?.length) continue
    if (sheet.metadata?.officeChartSheet !== undefined) throw new TypeError('图表工作表不支持单元格评论。')
    const cells = new Set((sheet.cellNotes ?? []).map(note => `${note.row}:${note.col}`))
    for (const thread of sheet.cellThreads) {
      const key = `${thread.row}:${thread.col}`
      if (cells.has(key)) throw new Error('单元格评论和旧式批注不能占用同一个文件锚点。')
      cells.add(key)
      for (const message of sheetThreadMessages(thread)) {
        if (messageIds.has(message.id)) throw new TypeError('工作簿的评论消息 GUID 重复。')
        messageIds.add(message.id); countPerson(message.author)
        bytes += messageBytes + peopleBytes.encode(message.text).length
        for (const mention of message.mentions ?? []) { bytes += mentionBytes; countPerson(mention.person) }
        if (bytes > SHEET_CELL_THREAD_BYTE_LIMIT || messageIds.size > SHEET_CELL_THREAD_MESSAGE_LIMIT) throw new RangeError('工作簿单元格评论超出内容上限。')
      }
    }
  }
  return { bytes, messages: messageIds.size, people: people.size }
}

/** A copied discussion is independent, but its people remain the same. */
export function copySheetCellThread(thread: SheetCellThread, row = thread.row, col = thread.col): SheetCellThread {
  const copy = (message: SheetCellThreadMessage): SheetCellThreadMessage => ({ ...message, id: newSheetThreadId(), author: { ...message.author },
    ...(message.mentions ? { mentions: message.mentions.map(mention => ({ ...mention, person: { ...mention.person }, id: newSheetThreadId() })) } : {}) })
  return { ...thread, row, col, root: copy(thread.root), ...(thread.replies ? { replies: thread.replies.map(copy) } : {}) }
}

/** Compare coordinates and content for range authorization and history replay. */
export function changedSheetCommentRanges(before: Pick<SpreadsheetSheet, 'cellNotes' | 'cellThreads'>,
  after: Pick<SpreadsheetSheet, 'cellNotes' | 'cellThreads'>): CellRange[] {
  const changed = new Map<string, CellRange>()
  const diff = <T extends { row: number; col: number }>(previous?: T[], next?: T[]) => {
    if (equivalentModelData(previous ?? [], next ?? [])) return
    const oldItems = new Map(previous?.map(item => [`${item.row}:${item.col}`, item])), newItems = new Map(next?.map(item => [`${item.row}:${item.col}`, item]))
    for (const key of new Set([...oldItems.keys(), ...newItems.keys()])) {
      const old = oldItems.get(key), next = newItems.get(key)
      if (!equivalentModelData(old, next)) {
        const { row, col } = (old ?? next)!
        changed.set(key, { startRow: row, endRow: row, startCol: col, endCol: col })
      }
    }
  }
  diff(before.cellNotes, after.cellNotes); diff(before.cellThreads, after.cellThreads)
  return [...changed.values()]
}
