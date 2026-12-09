import type { PdfListItem } from './pdf-structured-content.ts'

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
  if (next === record) return records
  return [...records.slice(0, index), ...(next ? [next] : []), ...records.slice(index + 1)]
}

export function movePdfRecord<T extends { id: string }>(records: readonly T[], id: string, index: number): readonly T[] {
  const from = pdfRecordIndex(records, id)
  if (from === index) return records
  return insertPdfRecord(updatePdfRecord(records, id, () => undefined), index, records[from]!)
}

export function pdfListSubtreeEnd(items: readonly PdfListItem[], index: number): number {
  const level = items[index]!.level
  let end = index + 1
  while (items[end] && items[end]!.level > level) end++
  return end
}

export function removePdfListItem(items: readonly PdfListItem[], id: string): readonly PdfListItem[] {
  const index = pdfRecordIndex(items, id), end = pdfListSubtreeEnd(items, index)
  return [...items.slice(0, index), ...items.slice(index + 1, end).map(item => ({ ...item, level: item.level - 1 })), ...items.slice(end)]
}

export function pdfListItemLevelRange(items: readonly PdfListItem[], index: number): { min: number; max: number } {
  const end = pdfListSubtreeEnd(items, index)
  const root = items[index]!.level
  const lastOffset = items[end - 1]!.level - root
  const deepest = Math.max(...items.slice(index, end).map(item => item.level - root))
  return { min: Math.max(0, (items[end]?.level ?? 0) - lastOffset - 1), max: Math.min(8 - deepest, (items[index - 1]?.level ?? -1) + 1) }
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
