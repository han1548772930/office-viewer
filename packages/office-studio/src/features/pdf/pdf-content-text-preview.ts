import type { PdfContentObject } from './pdf-content-object-model.ts'

/** Temporary native backing for the input Canvas. Keeps page imagery, object
 * order and table geometry; the authoritative story is never modified. */
export function pdfContentTextBackdrop(object: PdfContentObject): PdfContentObject {
  if (object.wordArt || !object.body && object.kind !== 'text') throw new TypeError('PDF object has no editable text story.')
  const body = object.body
  if (!body) return { ...object, text: '' }
  const empty = <T extends { text: string }>(record: T): T & { list: null } => ({ ...record, text: '', textRuns: undefined, list: null })
  const backing = body.kind === 'paragraph' ? { ...body, blocks: body.blocks.map(empty) }
    : body.kind === 'list' ? { ...body, items: body.items.map(item => ({ ...empty(item), level: 0, paragraph: true })) }
      : { ...body, cells: body.cells.map(cell => ({ ...cell, text: '', list: null })) }
  return { ...object, text: '', body: backing }
}
