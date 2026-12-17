import { PdfObjectKind } from './pdf-kinds.ts'
import type { PdfContentObject } from './pdf-content-object-model.ts'
import type { PdfStructuredContent } from './pdf-structured-content.ts'

/** The native page backing has no draft glyphs, including table-cell runs. */
export function pdfContentBodyBackdrop(body: PdfStructuredContent): PdfStructuredContent {
  // Whole-record formatting lives on textStyle, not textRuns. Neither has
  // pixels on the text-free backing. Keep cell styles and table borders.
  const empty = <T extends { text: string }>(record: T): T & { list: null } => ({ ...record, text: '', textStyle: undefined, textRuns: undefined, list: null })
  return body.kind === PdfObjectKind.PARAGRAPH ? { ...body, blocks: body.blocks.map(empty) }
    : body.kind === PdfObjectKind.LIST ? { ...body, items: body.items.map(item => ({ ...empty(item), level: 0, paragraph: true })) }
      : { ...body, cells: body.cells.map(empty) }
}

/** Temporary native backing for the input Canvas. Keeps page imagery, object
 * order and table geometry; the authoritative story is never modified. */
export function pdfContentTextBackdrop(object: PdfContentObject): PdfContentObject {
  if (object.wordArt || !object.body && object.kind !== PdfObjectKind.TEXT) throw new TypeError('PDF object has no editable text story.')
  const body = object.body
  if (!body) return { ...object, text: '' }
  return { ...object, text: '', body: pdfContentBodyBackdrop(body) }
}
