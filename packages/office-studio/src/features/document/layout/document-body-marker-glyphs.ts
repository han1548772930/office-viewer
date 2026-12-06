import type { DocumentRun } from '../model/document-model'
import { documentNoteReferenceOffsets } from '../model/document-note-boundary'
import type { LayoutMeasurer, LayoutPositionedNoteGlyphDisplay } from './document-layout-types'
import type { RawGlyph } from './document-text-layout'

/** Insert zero-source-width decorations in their real UTF-16/reference order.
 * Split a text grapheme only when the authored symbol physically separates it. */
export function insertDocumentBodyMarkerGlyphs(tokens: readonly RawGlyph[], labels: readonly LayoutPositionedNoteGlyphDisplay[],
  fullRuns: readonly DocumentRun[], sourceOffset: number, length: number, measurer: LayoutMeasurer,
  glyph: (label: LayoutPositionedNoteGlyphDisplay, run?: DocumentRun) => RawGlyph): RawGlyph[] {
  const selected = labels.filter(label => label.offset >= sourceOffset && label.offset <= sourceOffset + length)
  if (!selected.length) return [...tokens]
  const references = documentNoteReferenceOffsets(fullRuns), byId = new Map(references.map((reference, index) => [reference.runId, index]))
  const visibleRuns = new Set(tokens.map(token => token.run.id)), preceding = references.filter(reference => !visibleRuns.has(reference.runId)
    && reference.startOffset === sourceOffset && reference.endOffset === sourceOffset)
  let rank = references.filter(reference => reference.endOffset < sourceOffset
    || reference.endOffset === sourceOffset && reference.startOffset < sourceOffset).length + preceding.length
  const result: RawGlyph[] = []
  let index = 0
  const append = (label: LayoutPositionedNoteGlyphDisplay, run?: DocumentRun) => result.push(glyph(label, run))
  for (const token of tokens) {
    const referenceRank = token.note?.role === 'reference' ? byId.get(token.run.id) : undefined
    if (referenceRank !== undefined) rank = referenceRank
    const start = token.offset + sourceOffset, end = token.end + sourceOffset
    while (index < selected.length) {
      const label = selected[index]!
      if (label.offset > start || label.offset === start && label.noteReferenceCount > rank) break
      append(label, token.run); index++
    }
    let cursor = start
    while (index < selected.length && selected[index]!.offset < end) {
      const label = selected[index]!
      if (label.offset <= cursor || label.noteReferenceCount !== rank || token.note || token.imageAtom || token.shapeAtom || token.chartAtom || token.latex) {
        throw new RangeError('正文标记不能落在注释引用或嵌入对象内部。')
      }
      const text = token.text.slice(cursor - start, label.offset - start)
      if (text) result.push({ ...token, text, offset: cursor - sourceOffset, end: label.offset - sourceOffset, width: measurer.measure(text, token.font) })
      cursor = label.offset
      do { append(selected[index]!, token.run); index++ } while (index < selected.length && selected[index]!.offset === cursor && selected[index]!.noteReferenceCount === rank)
    }
    if (cursor === start) result.push(token)
    else {
      const text = token.text.slice(cursor - start)
      if (text) result.push({ ...token, text, offset: cursor - sourceOffset, width: measurer.measure(text, token.font) })
    }
    if (referenceRank !== undefined) rank = referenceRank + 1
  }
  for (; index < selected.length; index++) append(selected[index]!, tokens.at(-1)?.run)
  return result
}
