import { MAX_PDF_PARAGRAPH_BLOCKS, nextPdfRecordId, type PdfListItem, type PdfParagraphBlock } from './pdf-structured-content.ts'

/** Splits one text record at a UTF-16 selection and inherits its paragraph and text formatting. */
export function splitPdfTextRecord<T extends PdfParagraphBlock>(records: readonly T[], id: string, start: number, end = start,
  prefix = 'paragraph'): { records: readonly T[]; id: string } {
  const index = pdfRecordIndex(records, id), current = records[index]!
  if (records.length >= MAX_PDF_PARAGRAPH_BLOCKS) throw new RangeError('PDF paragraph block limit exceeded.')
  const dividesSurrogate = (offset: number) => offset > 0 && offset < current.text.length
    && current.text.charCodeAt(offset - 1) >= 0xd800 && current.text.charCodeAt(offset - 1) <= 0xdbff
    && current.text.charCodeAt(offset) >= 0xdc00 && current.text.charCodeAt(offset) <= 0xdfff
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > current.text.length
    || dividesSurrogate(start) || dividesSurrogate(end)) throw new RangeError('Invalid PDF text split selection.')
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
