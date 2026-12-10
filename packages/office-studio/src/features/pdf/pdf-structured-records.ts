import { MAX_PDF_PARAGRAPH_BLOCKS, MAX_PDF_TEXT_RECORD_BYTES, MAX_PDF_TEXT_RUNS, nextPdfRecordId, normalizePdfTextRuns,
  type PdfBlockTextStyle, type PdfListItem, type PdfParagraphBlock, type PdfTextRun } from './pdf-structured-content.ts'

/** A collapsed UTF-16 selection in the surviving durable record. */
export interface PdfTextRecordSelection { readonly id: string; readonly offset: number }
export type PdfTextDeleteDirection = 'backward' | 'forward'
export interface PdfTextRecordBoundaryResult<T extends PdfParagraphBlock> extends PdfTextRecordSelection { readonly records: readonly T[] }

export function validatePdfTextRecordSelection(text: string, start: number, end: number): void {
  const dividesSurrogate = (offset: number) => offset > 0 && offset < text.length
    && text.charCodeAt(offset - 1) >= 0xd800 && text.charCodeAt(offset - 1) <= 0xdbff
    && text.charCodeAt(offset) >= 0xdc00 && text.charCodeAt(offset) <= 0xdfff
  if (!Number.isSafeInteger(start) || !Number.isSafeInteger(end) || start < 0 || end < start || end > text.length
    || dividesSurrogate(start) || dividesSurrogate(end)) throw new RangeError('Invalid PDF text selection.')
}

function atDeleteBoundary(text: string, direction: PdfTextDeleteDirection, start: number, end: number): boolean {
  if (direction !== 'backward' && direction !== 'forward') throw new RangeError('Invalid PDF text delete direction.')
  validatePdfTextRecordSelection(text, start, end)
  return start === end && start === (direction === 'backward' ? 0 : text.length)
}

/** Expands a legacy uniform record without changing its persisted representation. */
export function pdfTextRecordRuns(record: PdfParagraphBlock): readonly PdfTextRun[] {
  return normalizePdfTextRuns(record.text, record.textRuns)
    ?? (record.text ? [{ start: 0, end: record.text.length, textStyle: record.textStyle }] : [])
}

/** Resolves the record-local style at a UTF-16 caret; each run inherits only the object. */
export function pdfTextRecordStyleAt(record: PdfParagraphBlock, offset: number, affinity: 'forward' | 'backward' = 'forward'): PdfBlockTextStyle | undefined {
  validatePdfTextRecordSelection(record.text, offset, offset)
  const runs = pdfTextRecordRuns(record)
  const target = affinity === 'backward' && offset > 0 ? offset - 1 : Math.min(offset, Math.max(0, record.text.length - 1))
  return runs.find(run => run.start <= target && target < run.end)?.textStyle ?? (runs.length ? undefined : record.textStyle)
}

function withTextRuns<T extends PdfParagraphBlock>(record: T, text: string, runs: readonly PdfTextRun[], emptyStyle: PdfBlockTextStyle | undefined): T {
  if (text.length > MAX_PDF_TEXT_RECORD_BYTES || new TextEncoder().encode(text).length > MAX_PDF_TEXT_RECORD_BYTES) {
    throw new RangeError('PDF text record exceeds the text limit.')
  }
  const normalized = normalizePdfTextRuns(text, runs)
  const { textRuns: _runs, ...base } = record
  if (!normalized || normalized.length === 1) return { ...base, text, textStyle: normalized?.[0]?.textStyle ?? (normalized ? undefined : emptyStyle) } as T
  return { ...record, text, textRuns: normalized }
}

function slicedRuns(runs: readonly PdfTextRun[], start: number, end: number, shift = -start): PdfTextRun[] {
  return runs.flatMap(run => {
    const from = Math.max(start, run.start), to = Math.min(end, run.end)
    return from < to ? [{ start: from + shift, end: to + shift, textStyle: run.textStyle }] : []
  })
}

/** Changes a UTF-16 range and preserves untouched formatting; inserted text inherits its insertion style. */
export function replacePdfTextRecordRange<T extends PdfParagraphBlock>(record: T, start: number, end: number, inserted: string): T {
  validatePdfTextRecordSelection(record.text, start, end)
  if (typeof inserted !== 'string') throw new TypeError('Invalid PDF replacement text.')
  if (record.text.length - (end - start) + inserted.length > MAX_PDF_TEXT_RECORD_BYTES) throw new RangeError('PDF text record exceeds the text limit.')
  const runs = pdfTextRecordRuns(record), offset = inserted.length - (end - start)
  const style = pdfTextRecordStyleAt(record, start, start === end ? 'backward' : 'forward')
  return withTextRuns(record, record.text.slice(0, start) + inserted + record.text.slice(end), [
    ...slicedRuns(runs, 0, start, 0),
    ...(inserted ? [{ start, end: start + inserted.length, textStyle: style }] : []),
    ...slicedRuns(runs, end, record.text.length, offset),
  ], style)
}

/** Applies disjoint original-text ranges in one allocation and one formatting normalization. */
export function replacePdfTextRecordRanges<T extends PdfParagraphBlock>(record: T,
  edits: readonly { readonly start: number; readonly end: number; readonly text: string }[]): T {
  if (!Array.isArray(edits) || edits.length > MAX_PDF_TEXT_RECORD_BYTES) throw new RangeError('Invalid PDF text replacement ranges.')
  if (!edits.length) return record
  const source = pdfTextRecordRuns(record), runs: PdfTextRun[] = [], parts: string[] = []
  const styleKeys = source.map(run => JSON.stringify(run.textStyle ?? {}))
  const encoder = new TextEncoder()
  let cursor = 0, length = 0, bytes = 0, retainIndex = 0, styleIndex = 0, previousStyleKey: string | undefined
  let emptyStyle = record.textStyle
  const appendRun = (start: number, end: number, index: number) => {
    if (start === end) return
    const textStyle = source[index]?.textStyle ?? (source.length ? undefined : record.textStyle)
    const styleKey = styleKeys[index] ?? JSON.stringify(textStyle ?? {})
    const previous = runs.at(-1)
    if (previous && previous.end === start && previousStyleKey === styleKey) runs[runs.length - 1] = { ...previous, end }
    else {
      if (runs.length === MAX_PDF_TEXT_RUNS) throw new RangeError('PDF text run limit exceeded.')
      runs.push({ start, end, textStyle })
      previousStyleKey = styleKey
    }
  }
  const appendText = (text: string) => {
    if (length + text.length > MAX_PDF_TEXT_RECORD_BYTES) throw new RangeError('PDF text record exceeds the text limit.')
    bytes += encoder.encode(text).length
    if (bytes > MAX_PDF_TEXT_RECORD_BYTES) throw new RangeError('PDF text record exceeds the text limit.')
    parts.push(text)
  }
  const retain = (end: number) => {
    appendText(record.text.slice(cursor, end))
    while (retainIndex < source.length && source[retainIndex]!.end <= cursor) retainIndex++
    while (retainIndex < source.length && source[retainIndex]!.start < end) {
      const run = source[retainIndex]!
      appendRun(Math.max(cursor, run.start) + length - cursor, Math.min(end, run.end) + length - cursor, retainIndex)
      if (run.end > end) break
      retainIndex++
    }
    length += end - cursor
  }
  for (const edit of edits) {
    validatePdfTextRecordSelection(record.text, edit.start, edit.end)
    if (edit.start < cursor || typeof edit.text !== 'string') throw new RangeError('Invalid PDF text replacement ranges.')
    retain(edit.start)
    const target = edit.start === edit.end && edit.start > 0 ? edit.start - 1 : Math.min(edit.start, Math.max(0, record.text.length - 1))
    while (styleIndex + 1 < source.length && source[styleIndex]!.end <= target) styleIndex++
    if (edit === edits[0]) emptyStyle = source[styleIndex]?.textStyle ?? (source.length ? undefined : record.textStyle)
    appendText(edit.text)
    appendRun(length, length + edit.text.length, styleIndex)
    length += edit.text.length
    cursor = edit.end
  }
  retain(record.text.length)
  return withTextRuns(record, parts.join(''), runs, emptyStyle)
}

/** Preserves runs for the smallest contiguous replacement represented by a plain-text input update. */
export function updatePdfTextRecord<T extends PdfParagraphBlock>(record: T, text: string): T {
  if (record.text === text) return record
  if (typeof text !== 'string') throw new TypeError('Invalid PDF replacement text.')
  if (text.length > MAX_PDF_TEXT_RECORD_BYTES) throw new RangeError('PDF text record exceeds the text limit.')
  let start = 0, suffix = 0
  while (start < record.text.length && start < text.length && record.text[start] === text[start]) start++
  if (start > 0 && /[\uD800-\uDBFF]/u.test(record.text[start - 1]!) && /[\uDC00-\uDFFF]/u.test(record.text[start] ?? '')) start--
  while (suffix < record.text.length - start && suffix < text.length - start
    && record.text[record.text.length - suffix - 1] === text[text.length - suffix - 1]) suffix++
  while (suffix > 0 && (/[\uDC00-\uDFFF]/u.test(record.text[record.text.length - suffix]!)
    || /[\uDC00-\uDFFF]/u.test(text[text.length - suffix]!))) suffix--
  return replacePdfTextRecordRange(record, start, record.text.length - suffix, text.slice(start, text.length - suffix))
}

/** Applies whole-record typography without erasing other differences between runs. */
export function setPdfTextRecordStyle<T extends PdfParagraphBlock>(record: T, patch: PdfBlockTextStyle): T {
  const textStyle = { ...record.textStyle, ...patch }
  return withTextRuns({ ...record, textStyle }, record.text, pdfTextRecordRuns(record).map(run => ({ ...run, textStyle: { ...run.textStyle, ...patch } })), textStyle)
}

/** Applies typography to a nonempty UTF-16 selection while retaining all other runs. */
export function setPdfTextRecordRangeStyle<T extends PdfParagraphBlock>(record: T, start: number, end: number, patch: PdfBlockTextStyle): T {
  validatePdfTextRecordSelection(record.text, start, end)
  if (start === end) {
    if (record.text) throw new RangeError('Select PDF text before applying range formatting.')
    return setPdfTextRecordStyle(record, patch)
  }
  const runs = pdfTextRecordRuns(record)
  return withTextRuns(record, record.text, [
    ...slicedRuns(runs, 0, start, 0),
    ...slicedRuns(runs, start, end, 0).map(run => ({ ...run, textStyle: { ...run.textStyle, ...patch } })),
    ...slicedRuns(runs, end, record.text.length, 0),
  ], record.textStyle)
}

/**
 * Handles only a collapsed Backspace/Delete at a record boundary. The left ID
 * survives and the caret stays at the join. Each side retains its local text
 * styles through explicit UTF-16 runs when the formatting differs.
 */
export function deletePdfTextRecordBoundary<T extends PdfParagraphBlock>(records: readonly T[], id: string,
  direction: PdfTextDeleteDirection, start: number, end = start): PdfTextRecordBoundaryResult<T> | null {
  const index = pdfRecordIndex(records, id), current = records[index]!
  if (!atDeleteBoundary(current.text, direction, start, end)) return null
  if (direction === 'backward' && current.list) {
    const level = current.list.level ?? 0
    const record = { ...current, list: level > 0 ? { ...current.list, level: level - 1 } : null }
    return { records: updatePdfRecord(records, id, () => record), id, offset: 0 }
  }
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
  const text = left.text + right.text
  if (text.length > MAX_PDF_TEXT_RECORD_BYTES || new TextEncoder().encode(text).length > MAX_PDF_TEXT_RECORD_BYTES) {
    throw new RangeError('PDF merged text record exceeds the text limit.')
  }
  const source = left.text ? left : right
  const merged = withTextRuns({ ...left, style: source.style, textStyle: source.textStyle }, text, [
    ...pdfTextRecordRuns(left), ...pdfTextRecordRuns(right).map(run => ({ ...run, start: run.start + left.text.length, end: run.end + left.text.length })),
  ], source.textStyle)
  return { records: [...records.slice(0, leftIndex), merged, ...records.slice(leftIndex + 2)], id: left.id, offset: left.text.length }
}

/** Backspace lowers/exits a list first; merges reattach the removed item's descendants. */
export function deletePdfListItemBoundary(items: readonly PdfListItem[], id: string, direction: PdfTextDeleteDirection,
  start: number, end = start): PdfTextRecordBoundaryResult<PdfListItem> | null {
  const index = pdfRecordIndex(items, id), current = items[index]!
  if (!atDeleteBoundary(current.text, direction, start, end)) return null
  if (direction === 'backward' && !current.paragraph && current.list !== null) {
    const records = current.level > 0
      ? setPdfListItemLevel(items, id, current.level - 1)
      : setPdfListItemParagraph(items, id, true)
    return { records, id, offset: 0 }
  }
  const next = deletePdfTextRecordBoundary(items, id, direction, start, end)
  if (!next || next.records.length === items.length) return next
  const leftIndex = direction === 'backward' ? index - 1 : index, rightIndex = leftIndex + 1
  const left = items[leftIndex]!, right = items[rightIndex]!, subtreeEnd = pdfListSubtreeEnd(items, rightIndex)
  const delta = (left.paragraph || left.list === null ? -1 : left.level) - right.level
  const records = next.records.map((item, nextIndex) => {
    if (nextIndex < rightIndex || nextIndex >= subtreeEnd - 1 || !delta) return item
    const level = item.level + delta
    if (level < 0 || level > 8) throw new RangeError('PDF merged list exceeds the nesting level limit.')
    return { ...item, level, ...(item.list ? { list: { ...item.list, level } } : {}) }
  })
  return { ...next, records }
}

/** Splits one text record at a UTF-16 selection and inherits its paragraph and text formatting. */
export function splitPdfTextRecord<T extends PdfParagraphBlock>(records: readonly T[], id: string, start: number, end = start,
  prefix = 'paragraph'): { records: readonly T[]; id: string } {
  const index = pdfRecordIndex(records, id), current = records[index]!
  if (records.length >= MAX_PDF_PARAGRAPH_BLOCKS) throw new RangeError('PDF paragraph block limit exceeded.')
  validatePdfTextRecordSelection(current.text, start, end)
  const nextId = nextPdfRecordId(prefix, records)
  const runs = pdfTextRecordRuns(current)
  const first = withTextRuns(current, current.text.slice(0, start), slicedRuns(runs, 0, start), pdfTextRecordStyleAt(current, start, 'backward'))
  const next = withTextRuns({ ...current, id: nextId }, current.text.slice(end), slicedRuns(runs, end, current.text.length), pdfTextRecordStyleAt(current, end))
  return { records: [...records.slice(0, index), first, next, ...records.slice(index + 1)], id: nextId }
}

/** Enter lowers an empty listed paragraph or removes its root marker without changing its identity. */
export function enterPdfTextRecord<T extends PdfParagraphBlock>(records: readonly T[], id: string, start: number, end = start,
  prefix = 'paragraph'): { records: readonly T[]; id: string } {
  const current = records[pdfRecordIndex(records, id)]!
  validatePdfTextRecordSelection(current.text, start, end)
  if (current.text !== '' || !current.list) return splitPdfTextRecord(records, id, start, end, prefix)
  const level = current.list.level ?? 0
  const record = { ...current, list: level > 0 ? { ...current.list, level: level - 1 } : null }
  return { records: updatePdfRecord(records, id, () => record), id }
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
  if (items[index]!.paragraph || items[index]!.list === null) return index + 1
  const level = items[index]!.level
  let end = index + 1
  while (items[end] && !items[end]!.paragraph && items[end]!.list !== null && items[end]!.level > level) end++
  return end
}

export function removePdfListItem(items: readonly PdfListItem[], id: string): readonly PdfListItem[] {
  const index = pdfRecordIndex(items, id), end = pdfListSubtreeEnd(items, index)
  return [...items.slice(0, index), ...items.slice(index + 1, end).map(item => ({ ...item, level: item.level - 1,
    ...(item.list ? { list: { ...item.list, level: item.level - 1 } } : {}) })), ...items.slice(end)]
}

export function pdfListItemLevelRange(items: readonly PdfListItem[], index: number): { min: number; max: number } {
  if (items[index]!.paragraph || items[index]!.list === null) return { min: 0, max: 0 }
  const end = pdfListSubtreeEnd(items, index)
  const root = items[index]!.level
  const lastOffset = items[end - 1]!.level - root
  const deepest = Math.max(...items.slice(index, end).map(item => item.level - root))
  const previous = items[index - 1]
  return { min: Math.max(0, (items[end]?.level ?? 0) - lastOffset - 1), max: Math.min(8 - deepest,
    (previous?.paragraph || previous?.list === null ? -1 : previous?.level ?? -1) + 1) }
}

/** Toggles a top-level item, promoting its descendants when the list marker is removed. */
export function setPdfListItemParagraph(items: readonly PdfListItem[], id: string, paragraph: boolean): readonly PdfListItem[] {
  const index = pdfRecordIndex(items, id), current = items[index]!
  if (typeof paragraph !== 'boolean') throw new TypeError('Invalid PDF list paragraph marker.')
  if (current.level !== 0) throw new RangeError('An ordinary PDF paragraph must have level zero.')
  if (!!current.paragraph === paragraph && (paragraph ? !current.list : current.list !== null)) return items
  const { paragraph: _paragraph, ...record } = current
  const next = paragraph ? { ...record, paragraph: true, ...(current.list === undefined ? {} : { list: null }) }
    : { ...record, ...(current.list === undefined ? {} : { list: undefined }) }
  const end = pdfListSubtreeEnd(items, index)
  return [...items.slice(0, index), next,
    ...items.slice(index + 1, end).map(item => paragraph ? { ...item, level: item.level - 1,
      ...(item.list ? { list: { ...item.list, level: item.level - 1 } } : {}) } : item), ...items.slice(end)]
}

/** Enter follows the document list behavior: lower an empty nested item, exit an empty root, or split. */
export function enterPdfListItem(items: readonly PdfListItem[], id: string, start: number, end = start): { records: readonly PdfListItem[]; id: string } {
  const current = items[pdfRecordIndex(items, id)]!
  if (current.paragraph || current.list === null || current.text !== '') return splitPdfTextRecord(items, id, start, end, 'item')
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
  return [...items.slice(0, index), ...items.slice(index, end).map(item => ({ ...item, level: item.level + delta,
    ...(item.list ? { list: { ...item.list, level: item.level + delta } } : {}) })), ...items.slice(end)]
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
