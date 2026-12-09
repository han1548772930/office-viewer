import { normalizeContentObject, type PdfContentObject } from './pdf-content-object-model.ts'
import type { PdfTableContent } from './pdf-structured-content.ts'

export const MAX_PDF_TEXT_REPLACEMENT_TARGETS = 65_536

function coveredTableCells(table: PdfTableContent): ReadonlySet<number> {
  const covered = new Set<number>()
  for (const merged of table.merges) {
    for (let row = merged.top; row <= merged.bottom; row++) for (let column = merged.left; column <= merged.right; column++) {
      if (row !== merged.top || column !== merged.left) covered.add(row * table.columnCount + column)
    }
  }
  return covered
}

function visitEditableText(objects: readonly PdfContentObject[], visit: (id: string, text: string) => string): readonly PdfContentObject[] {
  let sequence = 0
  const supply = (text: string) => text ? visit(String(++sequence), text) : text
  function record<T extends { readonly text: string }>(record: T): T {
    const text = supply(record.text)
    return text !== record.text ? { ...record, text } : record
  }
  return objects.map(object => {
    const { body } = object
    if (!body) return object.kind === 'text' ? record(object) : object
    if (body.kind === 'paragraph') {
      const blocks = body.blocks.map(record)
      if (blocks.every((block, index) => block === body.blocks[index])) return object
      return Object.freeze({ ...object, ...normalizeContentObject({ ...object, body: { ...body, blocks } }) })
    }
    if (body.kind === 'list') {
      const items = body.items.map(record)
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
export function pdfObjectReplacementTargets(objects: readonly PdfContentObject[]): readonly { id: string; text: string }[] {
  const targets: { id: string; text: string }[] = []
  visitEditableText(objects, (id, text) => { targets.push({ id, text }); return text })
  if (targets.length > MAX_PDF_TEXT_REPLACEMENT_TARGETS) throw new RangeError('PDF text replacement target budget exceeded.')
  return targets
}

export function applyPdfObjectReplacements(objects: readonly PdfContentObject[], replacements: ReadonlyMap<string, string>): readonly PdfContentObject[] {
  return Object.freeze(visitEditableText(objects, (id, text) => replacements.get(id) ?? text).map(object => Object.freeze(object)))
}
