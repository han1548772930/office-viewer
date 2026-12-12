import { newSheetThreadId, SHEET_CELL_THREAD_TEXT_LIMIT, type SheetCellThreadMention,
  type SheetCellThreadPerson } from '../../domain/sheet-cell-threads.ts'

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
