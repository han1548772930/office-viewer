import { MAX_PDF_PARAGRAPH_BLOCKS, MAX_PDF_TEXT_RECORD_BYTES, nextPdfRecordId, pdfStructuredRgb,
  type PdfBlockTextStyle, type PdfListItem, type PdfParagraphBlock } from './pdf-structured-content.ts'

/** A collapsed UTF-16 selection in the surviving durable record. */
export interface PdfTextRecordSelection { readonly id: string; readonly offset: number }
export type PdfTextDeleteDirection = 'backward' | 'forward'
export interface PdfTextRecordBoundaryResult<T extends PdfParagraphBlock> extends PdfTextRecordSelection { readonly records: readonly T[] }

function validateTextSelection(text: string, start: number, end: number): void {
  const dividesSurrogate = (offset: number) => offset > 0 && offset < text.length
    && text.charCodeAt(offset - 1) >= 0xd800 && text.charCodeAt(offset - 1) <= 0xdbff
    && text.charCodeAt(offset) >= 0xdc00 && text.charCodeAt(offset) <= 0xdfff
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > text.length
    || dividesSurrogate(start) || dividesSurrogate(end)) throw new RangeError('Invalid PDF text selection.')
}

function atDeleteBoundary(text: string, direction: PdfTextDeleteDirection, start: number, end: number): boolean {
  if (direction !== 'backward' && direction !== 'forward') throw new RangeError('Invalid PDF text delete direction.')
  validateTextSelection(text, start, end)
  return start === end && start === (direction === 'backward' ? 0 : text.length)
}

function sameTextStyle(first?: PdfBlockTextStyle, second?: PdfBlockTextStyle): boolean {
  const keys = ['fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strikeout'] as const
  if (keys.some(key => first?.[key] !== second?.[key])) return false
  if (first?.fill === undefined || second?.fill === undefined) return first?.fill === second?.fill
  const left = pdfStructuredRgb(first.fill), right = pdfStructuredRgb(second.fill)
  return left.every((channel, index) => channel === right[index])
}

/**
 * Handles only a collapsed Backspace/Delete at a record boundary. The left ID
 * survives and the caret stays at the join. Mixed local text styles are rejected
 * until the structured model can preserve both runs; neither input is discarded.
 */
export function deletePdfTextRecordBoundary<T extends PdfParagraphBlock>(records: readonly T[], id: string,
  direction: PdfTextDeleteDirection, start: number, end = start): PdfTextRecordBoundaryResult<T> | null {
  const index = pdfRecordIndex(records, id), current = records[index]!
  if (!atDeleteBoundary(current.text, direction, start, end)) return null
  // Univer doc-delete.command.ts clears an empty centered paragraph or its
  // leading indentation before removing the preceding paragraph boundary.
  if (direction === 'backward') {
    const style = current.style
    let reset: T | undefined
    if (current.text === '' && style?.align === 'center') reset = { ...current, style: { ...style, align: 'left' } }
    else if ((style?.indent ?? 0) > 0 || (style?.firstLineIndent ?? 0) > 0) {
      const { indent: _indent, firstLineIndent: _firstLineIndent, ...remaining } = style!
      reset = { ...current, style: remaining }
    }
    if (reset) return { records: updatePdfRecord(records, id, () => reset), id, offset: 0 }
  }
  const leftIndex = direction === 'backward' ? index - 1 : index
  const left = records[leftIndex], right = records[leftIndex + 1]
  if (!left || !right) return null
  if (left.text && right.text && !sameTextStyle(left.textStyle, right.textStyle)) {
    throw new TypeError('Cannot merge PDF records with different local text styles.')
  }
  const text = left.text + right.text
  if (text.length > MAX_PDF_TEXT_RECORD_BYTES || new TextEncoder().encode(text).length > MAX_PDF_TEXT_RECORD_BYTES) {
    throw new RangeError('PDF merged text record exceeds the text limit.')
  }
  const source = left.text ? left : right
  const merged = { ...left, text, style: source.style, textStyle: source.textStyle }
  return { records: [...records.slice(0, leftIndex), merged, ...records.slice(leftIndex + 2)], id: left.id, offset: left.text.length }
}

/** Backspace lowers/exits a list first; merges reattach the removed item's descendants. */
export function deletePdfListItemBoundary(items: readonly PdfListItem[], id: string, direction: PdfTextDeleteDirection,
  start: number, end = start): PdfTextRecordBoundaryResult<PdfListItem> | null {
  const index = pdfRecordIndex(items, id), current = items[index]!
  if (!atDeleteBoundary(current.text, direction, start, end)) return null
  if (direction === 'backward' && !current.paragraph) {
    const records = current.level > 0
      ? setPdfListItemLevel(items, id, current.level - 1)
      : setPdfListItemParagraph(items, id, true)
    return { records, id, offset: 0 }
  }
  const next = deletePdfTextRecordBoundary(items, id, direction, start, end)
  if (!next || next.records.length === items.length) return next
  const leftIndex = direction === 'backward' ? index - 1 : index, rightIndex = leftIndex + 1
  const left = items[leftIndex]!, right = items[rightIndex]!, subtreeEnd = pdfListSubtreeEnd(items, rightIndex)
  const delta = (left.paragraph ? -1 : left.level) - right.level
  const records = next.records.map((item, nextIndex) => {
    if (nextIndex < rightIndex || nextIndex >= subtreeEnd - 1 || !delta) return item
    const level = item.level + delta
    if (level < 0 || level > 8) throw new RangeError('PDF merged list exceeds the nesting level limit.')
    return { ...item, level }
  })
  return { ...next, records }
}

/** Splits one text record at a UTF-16 selection and inherits its paragraph and text formatting. */
export function splitPdfTextRecord<T extends PdfParagraphBlock>(records: readonly T[], id: string, start: number, end = start,
  prefix = 'paragraph'): { records: readonly T[]; id: string } {
  const index = pdfRecordIndex(records, id), current = records[index]!
  if (records.length >= MAX_PDF_PARAGRAPH_BLOCKS) throw new RangeError('PDF paragraph block limit exceeded.')
  validateTextSelection(current.text, start, end)
  const nextId = nextPdfRecordId(prefix, records)
  const first = { ...current, text: current.text.slice(0, start) }
  const next = { ...current, id: nextId, text: current.text.slice(end) }
  return { records: [...records.slice(0, index), first, next, ...records.slice(index + 1)], id: nextId }
}

export function insertPdfRecord<T>(records: readonly T[], index: number, record: T): readonly T[] {
  if (!Number.isSafeInteger(index) || index < 0 || index > records.length) throw new RangeError('Invalid PDF content insertion index.')
  return [...records.slice(0, index), record, ...records.slice(index)]
}

export function pdfRecordIndex(records: readonly { id: string }[], id: string): number {
  const index = records.findIndex(record => record.id === id)
  if (index < 0) throw new RangeError('PDF content record no longer exists.')
  return index
}

export function updatePdfRecord<T extends { id: string }>(records: readonly T[], id: string, update: (record: T) => T | undefined): readonly T[] {
  const index = pdfRecordIndex(records, id)
  const record = records[index]!, next = update(record)
  if (next && next.id !== record.id) throw new RangeError('PDF content updates must preserve record identity.')
  if (next === record) return records
  return [...records.slice(0, index), ...(next ? [next] : []), ...records.slice(index + 1)]
}

export function movePdfRecord<T extends { id: string }>(records: readonly T[], id: string, index: number): readonly T[] {
  const from = pdfRecordIndex(records, id)
  if (from === index) return records
  return insertPdfRecord(updatePdfRecord(records, id, () => undefined), index, records[from]!)
}

export function pdfListSubtreeEnd(items: readonly PdfListItem[], index: number): number {
  if (items[index]!.paragraph) return index + 1
  const level = items[index]!.level
  let end = index + 1
  while (items[end] && !items[end]!.paragraph && items[end]!.level > level) end++
  return end
}

export function removePdfListItem(items: readonly PdfListItem[], id: string): readonly PdfListItem[] {
  const index = pdfRecordIndex(items, id), end = pdfListSubtreeEnd(items, index)
  return [...items.slice(0, index), ...items.slice(index + 1, end).map(item => ({ ...item, level: item.level - 1 })), ...items.slice(end)]
}

export function pdfListItemLevelRange(items: readonly PdfListItem[], index: number): { min: number; max: number } {
  if (items[index]!.paragraph) return { min: 0, max: 0 }
  const end = pdfListSubtreeEnd(items, index)
  const root = items[index]!.level
  const lastOffset = items[end - 1]!.level - root
  const deepest = Math.max(...items.slice(index, end).map(item => item.level - root))
  const previous = items[index - 1]
  return { min: Math.max(0, (items[end]?.level ?? 0) - lastOffset - 1), max: Math.min(8 - deepest, (previous?.paragraph ? -1 : previous?.level ?? -1) + 1) }
}

/** Toggles a top-level item, promoting its descendants when the list marker is removed. */
export function setPdfListItemParagraph(items: readonly PdfListItem[], id: string, paragraph: boolean): readonly PdfListItem[] {
  const index = pdfRecordIndex(items, id), current = items[index]!
  if (typeof paragraph !== 'boolean') throw new TypeError('Invalid PDF list paragraph marker.')
  if (current.level !== 0) throw new RangeError('An ordinary PDF paragraph must have level zero.')
  if (!!current.paragraph === paragraph) return items
  const { paragraph: _paragraph, ...record } = current
  const next = paragraph ? { ...record, paragraph: true } : record
  const end = pdfListSubtreeEnd(items, index)
  return [...items.slice(0, index), next,
    ...items.slice(index + 1, end).map(item => paragraph ? { ...item, level: item.level - 1 } : item), ...items.slice(end)]
}

/** Enter follows the document list behavior: lower an empty nested item, exit an empty root, or split. */
export function enterPdfListItem(items: readonly PdfListItem[], id: string, start: number, end = start): { records: readonly PdfListItem[]; id: string } {
  const current = items[pdfRecordIndex(items, id)]!
  if (current.paragraph || current.text !== '') return splitPdfTextRecord(items, id, start, end, 'item')
  if (start !== 0 || end !== 0) throw new RangeError('Invalid PDF text split selection.')
  const records = current.level > 0
    ? setPdfListItemLevel(items, id, current.level - 1)
    : setPdfListItemParagraph(items, id, true)
  return { records, id }
}

export function setPdfListItemLevel(items: readonly PdfListItem[], id: string, level: number): readonly PdfListItem[] {
  const index = pdfRecordIndex(items, id)
  const { min, max } = pdfListItemLevelRange(items, index)
  if (!Number.isInteger(level) || level < min || level > max) throw new RangeError('Invalid PDF list item level.')
  const delta = level - items[index]!.level
  if (!delta) return items
  const end = pdfListSubtreeEnd(items, index)
  return [...items.slice(0, index), ...items.slice(index, end).map(item => ({ ...item, level: item.level + delta })), ...items.slice(end)]
}

export function pdfListSibling(items: readonly PdfListItem[], index: number, offset: -1 | 1): number | undefined {
  const level = items[index]!.level
  let neighbor = offset === 1 ? pdfListSubtreeEnd(items, index) : index - 1
  if (offset === -1) while (neighbor >= 0 && items[neighbor]!.level > level) neighbor--
  if (items[neighbor]?.level === level) return neighbor
}

export function movePdfListItem(items: readonly PdfListItem[], id: string, offset: -1 | 1): readonly PdfListItem[] {
  const index = pdfRecordIndex(items, id), sibling = pdfListSibling(items, index, offset)
  if (sibling === undefined) return items
  const first = Math.min(index, sibling), second = Math.max(index, sibling), end = pdfListSubtreeEnd(items, second)
  return [...items.slice(0, first), ...items.slice(second, end), ...items.slice(first, second), ...items.slice(end)]
}
