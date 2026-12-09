import { normalizeContentObject, validateContentObjectEdits } from './pdf-content-object-model.ts'
import type { NativePdfOcrPage, PdfOcrSpan } from './pdf-ocr-model.ts'
import type { PdfPage } from './pdf-page-plan.ts'

const unspaced = /[\p{Script=Han}\p{Script=Hiragana}\p{Script=Katakana}]/u

function lineText(spans: readonly PdfOcrSpan[]): string {
  let text = ''
  for (const { text: word } of spans) {
    const tail = Array.from(text.slice(-4)).at(-1) ?? ''
    const head = String.fromCodePoint(word.codePointAt(0)!)
    text += (text && !/\s$/u.test(text) && !/^\s/u.test(word) && !(unspaced.test(tail) && unspaced.test(head)) ? ' ' : '') + word
  }
  return text
}

/** Build independent editable pages from the recognized reading order. The
 * original scanner image stays in its source document. */
export function editablePdfPagesFromOcr(pages: readonly PdfPage[], selection: readonly number[], results: readonly NativePdfOcrPage[]): readonly PdfPage[] {
  const recognized = new Map(results.map(result => [result.sourceIndex, result.spans]))
  const result: PdfPage[] = selection.map(index => {
    const page = pages[index]
    if (!page) throw new RangeError('PDF recognition page no longer exists.')
    const lines = new Map<number, PdfOcrSpan[]>()
    for (const span of recognized.get(index) ?? []) {
      const line = lines.get(span.line)
      if (line) line.push(span)
      else lines.set(span.line, [span])
    }
    const pageHeight = page.rotation % 180 === 0 ? page.height : page.width
    const contentObjects = [...lines.entries()].sort(([a], [b]) => a - b).map(([line, words]) => {
      words.sort((a, b) => a.order - b.order)
      const left = Math.min(...words.map(word => word.x))
      const top = Math.min(...words.map(word => word.y))
      const right = Math.min(1, Math.max(...words.map(word => word.x + word.width)))
      const bottom = Math.min(1, Math.max(...words.map(word => word.y + word.height)))
      const fontSize = Math.max(1, Math.min(288, (bottom - top) * pageHeight * .72))
      return { ...normalizeContentObject({ kind: 'text', text: lineText(words), fontSize, wrap: false,
        bounds: [left, top, right, bottom] }), id: `office-ocr-line-${line}`, basisRotation: page.rotation }
    })
    return { id: page.id, sourceIndex: null, width: page.width, height: page.height, rotation: page.rotation, contentObjects }
  })
  validateContentObjectEdits(result)
  return result
}
