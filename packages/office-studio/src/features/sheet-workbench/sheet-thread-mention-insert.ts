import { newSheetThreadId, SHEET_CELL_THREAD_TEXT_LIMIT, type SheetCellThreadMention,
  type SheetCellThread, type SheetCellThreadPerson } from '../../domain/sheet-cell-threads.ts'

/** Resolve the actual author in the current authorized directory, never by label. */
export function sheetThreadAuthorReply(thread: SheetCellThread | undefined, messageId: string,
  people: readonly SheetCellThreadPerson[], makeId = newSheetThreadId) {
  if (!thread || thread.resolved) return
  const message = thread.root.id === messageId ? thread.root : thread.replies?.find(item => item.id === messageId)
  if (!message) return
  const author = message.author
  const person = people.find(item => item.id === author.id)
  if (!person || person.userId !== author.userId || person.providerId !== author.providerId) return
  return insertSheetThreadMention('', [], 0, 0, person, makeId)
}

// The browser textarea exposes LF offsets even when an imported message still contains CRLF.
export function sheetThreadTextOffset(text: string, offset: number): number {
  let index = 0
  for (let i = 0; i < offset && index < text.length; i++) {
    if (text[index] === '\r' && text[index + 1] === '\n') index++
    index++
  }
  return index
}

function validBoundary(text: string, index: number): boolean {
  return Number.isInteger(index) && index >= 0 && index <= text.length
    && !(/[\uD800-\uDBFF]/u.test(text.charAt(index - 1)) && /[\uDC00-\uDFFF]/u.test(text.charAt(index)))
}

/** Replace only the selected UTF-16 span. Identical adjacent labels can belong to different people. */
export function insertSheetThreadMention(text: string, mentions: readonly SheetCellThreadMention[],
  start: number, end: number, person: SheetCellThreadPerson, makeId = newSheetThreadId) {
  if (!person.id.trim() || start > end || !validBoundary(text, start) || !validBoundary(text, end)) return
  const prefix = text.slice(0, start), suffix = text.slice(end)
  const label = `@${person.displayName || person.userId || person.id}`
  const before = prefix && !/\s$/u.test(prefix) ? `${prefix} ` : prefix
  const throughLabel = before + label + (/^\s/u.test(suffix) ? '' : ' ')
  const next = throughLabel + suffix
  if (next.length > SHEET_CELL_THREAD_TEXT_LIMIT) return
  const delta = throughLabel.length - end
  const kept = mentions.flatMap(mention => {
    if (mention.start + mention.length <= start) return [mention]
    return mention.start >= end ? [{ ...mention, start: mention.start + delta }] : []
  })
  kept.push({ id: makeId(), start: before.length, length: label.length, person })
  kept.sort((a, b) => a.start - b.start)
  return { text: next, mentions: kept, caret: throughLabel.replace(/\r\n/g, '\n').length }
}


/** Keep raw text intact. Imported overlapping ranges are colored once, without guessing a person. */
export function sheetThreadMentionParts(text: string, mentions?: readonly SheetCellThreadMention[]) {
  const parts: { text: string; mention: boolean }[] = []
  let cursor = 0
  for (const item of [...mentions ?? []].sort((a, b) => a.start - b.start)) {
    const end = item.start + item.length
    if (item.length <= 0 || !validBoundary(text, item.start) || !validBoundary(text, end) || end <= cursor) continue
    if (cursor < item.start) parts.push({ text: text.slice(cursor, item.start), mention: false })
    parts.push({ text: text.slice(Math.max(cursor, item.start), end), mention: true })
    cursor = end
  }
  if (cursor < text.length) parts.push({ text: text.slice(cursor), mention: false })
  return parts
}

/** The DOM normalizes CRLF. Translate all boundaries in a single pass, including duplicate labels. */
export function sheetThreadDomMentions(text: string, input: readonly SheetCellThreadMention[]) {
  if (!text.includes('\r\n')) return [...input]
  const offsets = new Uint32Array(text.length + 1)
  for (let i = 0; i < text.length; i++) {
    offsets[i + 1] = offsets[i]! + (text[i] === '\r' && text[i + 1] === '\n' ? 0 : 1)
  }
  return input.flatMap(item => {
    const start = offsets[item.start], end = offsets[item.start + item.length]
    return start === undefined || end === undefined || start >= end ? [] : [{ ...item, start, length: end - start }]
  })
}

/** Use the actual beforeinput range if both unchanged edges still match. Browser
 * autocorrection / undo can replace a larger range and use the generic diff. */
export function sheetThreadEditMentions(previous: string, next: string, mentions: readonly SheetCellThreadMention[],
  selection: { start: number; end: number; type: string }) {
  let { start, end } = selection
  if (start > end || !validBoundary(previous, start) || !validBoundary(previous, end)) return
  const delta = next.length - previous.length
  if (start === end && delta < 0) {
    if (selection.type === 'deleteContentBackward') start += delta
    else if (selection.type === 'deleteContentForward') end -= delta
    else return
  }
  if (start === end && delta === 0 || end + delta < start || !validBoundary(next, end + delta)
    || !validBoundary(previous, start) || !validBoundary(previous, end)
    || !next.startsWith(previous.slice(0, start)) || !next.endsWith(previous.slice(end))) return
  return mentions.flatMap(item => item.start + item.length <= start ? [item]
    : item.start >= end ? [{ ...item, start: item.start + delta }] : [])
}
