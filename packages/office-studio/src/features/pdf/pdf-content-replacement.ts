import { PdfObjectKind } from './pdf-kinds.ts'
import { normalizeContentObject, type NativePdfContentObject, type PdfContentObject } from './pdf-content-object-model.ts'
import type { PdfParagraphBlock, PdfTableContent } from './pdf-structured-content.ts'
import { replacePdfTextRecordRanges, updatePdfTextRecord } from './pdf-structured-records.ts'

export const MAX_PDF_TEXT_REPLACEMENT_TARGETS = 65_536

export interface PdfObjectTextReplacement {
  readonly text: string
  readonly edits?: readonly { readonly start: number; readonly end: number; readonly text: string }[]
}

export interface PdfObjectReplacementTarget {
  readonly id: string
  readonly text: string
  readonly sourceObjectId?: string
}

function replaceRecord<T extends PdfParagraphBlock>(record: T, replacement: string | PdfObjectTextReplacement): T {
  const text = typeof replacement === 'string' ? replacement : replacement.text
  const edits = typeof replacement === 'string' ? undefined : replacement.edits
  if (edits !== undefined) {
    const next = replacePdfTextRecordRanges(record, edits)
    if (next.text !== text) throw new RangeError('PDF replacement ranges do not reproduce the returned text.')
    return next.text === record.text ? record : next
  }
  if (record.textRuns && text !== record.text) {
    let start = 0, end = record.text.length, nextEnd = text.length
    while (start < end && start < nextEnd && record.text[start] === text[start]) start++
    while (end > start && nextEnd > start && record.text[end - 1] === text[nextEnd - 1]) { end--; nextEnd-- }
    if (record.textRuns.filter(run => run.start < end && start < run.end).length > 1) {
      throw new RangeError('PDF mixed-format replacement requires exact text ranges.')
    }
  }
  return updatePdfTextRecord(record, text)
}

function coveredTableCells(table: PdfTableContent): ReadonlySet<number> {
  const covered = new Set<number>()
  for (const merged of table.merges) {
    for (let row = merged.top; row <= merged.bottom; row++) for (let column = merged.left; column <= merged.right; column++) {
      if (row !== merged.top || column !== merged.left) covered.add(row * table.columnCount + column)
    }
  }
  return covered
}

function visitEditableText(objects: readonly PdfContentObject[], visit: (id: string, text: string, sourceObjectId?: string) => string | PdfObjectTextReplacement): readonly PdfContentObject[] {
  let sequence = 0
  const supply = (text: string, sourceObjectId?: string) => text ? visit(String(++sequence), text, sourceObjectId) : text
  function record<T extends { readonly text: string }>(record: T, sourceObjectId?: string): T {
    const replacement = supply(record.text, sourceObjectId)
    const text = typeof replacement === 'string' ? replacement : replaceRecord({ id: '', text: record.text }, replacement).text
    return text !== record.text ? { ...record, text } : record
  }
  return objects.map(object => {
    if (object.visible === false || object.locked) return object
    const { body } = object
    if (!body) return object.kind === PdfObjectKind.TEXT ? record(object, object.id.startsWith('native-text-') ? object.id : undefined) : object
    if (body.kind === PdfObjectKind.PARAGRAPH) {
      const blocks = body.blocks.map(block => replaceRecord(block, supply(block.text)))
      if (blocks.every((block, index) => block === body.blocks[index])) return object
      return Object.freeze({ ...object, ...normalizeContentObject({ ...object, body: { ...body, blocks } }) })
    }
    if (body.kind === PdfObjectKind.LIST) {
      const items = body.items.map(item => replaceRecord(item, supply(item.text)))
      if (items.every((item, index) => item === body.items[index])) return object
      return Object.freeze({ ...object, ...normalizeContentObject({ ...object, body: { ...body, items } }) })
    }
    const covered = coveredTableCells(body)
    const cells = body.cells.map((cell, index) => covered.has(index) ? cell : record(cell))
    if (cells.every((cell, index) => cell === body.cells[index])) return object
    return Object.freeze({ ...object, ...normalizeContentObject({ ...object, body: { ...body, cells } }) })
  })
}

/** Numeric task-local ids avoid combining arbitrary source IDs into oversized strings. */
export function pdfObjectReplacementTargets(objects: readonly PdfContentObject[], bindSourceOperations: boolean | readonly NativePdfContentObject[] = false): readonly PdfObjectReplacementTarget[] {
  const targets: PdfObjectReplacementTarget[] = []
  // An imported object's original neighbours are only meaningful until it moves or changes.
  const eligible = new Set<string>()
  if (typeof bindSourceOperations !== 'boolean') {
    const source = new Map(bindSourceOperations.map((object, index) => [object.id, { object, index }]))
    objects.forEach((object, index) => {
      const native = source.get(object.id)
      if (native?.index !== index || object.kind !== PdfObjectKind.TEXT) return
      const original = native.object
      if (object.text === original.text && object.angle === original.angle && object.direction === original.direction
        && object.basisRotation === (original.basisRotation ?? original.rotation)
        && object.bounds.every((value, position) => value === original.bounds[position])
        && object.flipX === original.flipX && !!object.flipY === !!original.flipY
        && object.fontName === original.fontName && object.fontSize === original.fontSize
        && object.charSpacing === original.charSpacing && object.horizontalScale === original.horizontalScale
        && object.bold === original.bold && object.italic === original.italic) eligible.add(object.id)
    })
  }
  visitEditableText(objects, (id, text, sourceObjectId) => {
    targets.push({ id, text, ...(sourceObjectId && (bindSourceOperations === true || eligible.has(sourceObjectId)) ? { sourceObjectId } : {}) })
    return text
  })
  if (targets.length > MAX_PDF_TEXT_REPLACEMENT_TARGETS) throw new RangeError('PDF text replacement target budget exceeded.')
  return targets
}

/** A split hit has one range per participating object but only one logical replacement. */
export function countPdfObjectReplacements(objects: readonly {
  count: number; edits?: readonly { joinId?: number; start: number }[]
}[]): number {
  const joined = new Set<number>()
  let total = 0
  for (const object of objects) {
    total += object.count
    for (const edit of object.edits ?? []) {
      if (edit.joinId === undefined) continue
      if (joined.has(edit.joinId)) total--
      else joined.add(edit.joinId)
    }
  }
  return total
}

export function applyPdfObjectReplacements(objects: readonly PdfContentObject[], replacements: ReadonlyMap<string, string | PdfObjectTextReplacement>): readonly PdfContentObject[] {
  return Object.freeze(visitEditableText(objects, (id, text) => replacements.get(id) ?? text).map(object => Object.freeze(object)))
}
