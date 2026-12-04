import type { DocumentBlock } from '../../../domain/model'
import { BIDI_CLASS, documentBidiClass } from './document-bidi-data'

export type DocumentTextDirection = 'auto' | 'ltr' | 'rtl'
/** Paragraph embeddings are produced only by the Unicode17 Rust engine. */
export interface DocumentBidiParagraph {
  text: string
  levels: Uint8Array
  baseLevels: Uint8Array
  paragraphLevel: number
}
export interface DocumentBidiGlyph {
  text: string
  displayText?: string
  bidiLevel?: number
  bidiBaseLevel?: number
  bidiOverride?: true
}

/** ECMA-376 17.3.2.30 is a higher-level class override, not a paragraph
 * direction change. Only the UAX9 input changes; source UTF-16 addresses,
 * shaping text and saved author text remain identical. Rust owns UAX9. */
export function documentRtlBidiText(text: string, spans: readonly { start: number; end: number }[]): string {
  if (!spans.length) return text
  let previous = 0, output = ''
  const insidePair = (offset: number) => offset > 0 && offset < text.length && text.charCodeAt(offset - 1) >= 0xd800 && text.charCodeAt(offset - 1) <= 0xdbff
    && text.charCodeAt(offset) >= 0xdc00 && text.charCodeAt(offset) <= 0xdfff
  for (const span of spans) {
    if (!Number.isSafeInteger(span.start) || !Number.isSafeInteger(span.end) || span.start < previous || span.end < span.start || span.end > text.length || insidePair(span.start) || insidePair(span.end)) throw new RangeError('DOC_BIDI_RTL_RANGE: RTL片段的源范围无效。')
    output += text.slice(previous, span.start)
    const source = text.slice(span.start, span.end), hebrew = /[\u0590-\u05ff\ufb1d-\ufb4f]/u.test(source)
    const characters = Array.from(source)
    for (let index = 0; index < characters.length; index++) {
      const character = characters[index]!, type = documentBidiClass(character.codePointAt(0)!)
      const numericNeighbor = hebrew && [characters[index - 1], characters[index + 1]].some(value => value !== undefined &&
        [BIDI_CLASS.EN, BIDI_CLASS.AN].some(type => type === documentBidiClass(value.codePointAt(0)!)))
      const override = type === BIDI_CLASS.WS || type === BIDI_CLASS.ON || type === BIDI_CLASS.NSM || type === BIDI_CLASS.BN || type === BIDI_CLASS.ES && !numericNeighbor
      output += override ? '\u200f'.repeat(character.length) : character
    }
    previous = span.end
  }
  return output + text.slice(previous)
}

function record(value: unknown): Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}
export function documentParagraphDirection(block: DocumentBlock): DocumentTextDirection {
  const authored = block.style.direction
  if (authored === 'auto' || authored === 'ltr' || authored === 'rtl') return authored
  const native = record(record(record(block.metadata.source).details).officeParagraphTabs)
  return native.version === 1 ? native.direction === 'rtl' ? 'rtl' : 'ltr' : 'auto'
}

/** UAX9 L1/L2 operate on complete graphemes, never reversed UTF-16 units.
 * Embeddings remain paragraph scoped; line-end whitespace is reset here. */
export function documentBidiVisualOrder<T extends DocumentBidiGlyph>(source: readonly T[], paragraphLevel = 0): T[] {
  const glyphs = source.map(glyph => ({ ...glyph, bidiLevel: glyph.bidiLevel ?? paragraphLevel }))
  let resetFrom: number | undefined = 0, previous = paragraphLevel
  for (let index = 0; index < glyphs.length; index++) {
    const glyph = glyphs[index]!, first = glyph.bidiOverride ? BIDI_CLASS.R : documentBidiClass((glyph.displayText ?? glyph.text).codePointAt(0) ?? 0x20)
    const base = glyph.bidiBaseLevel ?? paragraphLevel
    if (first === BIDI_CLASS.B || first === BIDI_CLASS.S) {
      resetFrom ??= index
      for (let reset = resetFrom; reset <= index; reset++) glyphs[reset]!.bidiLevel = base
      resetFrom = undefined
    } else if (first === BIDI_CLASS.WS || first === BIDI_CLASS.LRI || first === BIDI_CLASS.RLI || first === BIDI_CLASS.FSI || first === BIDI_CLASS.PDI) {
      resetFrom ??= index
    } else if (first === BIDI_CLASS.BN || first === BIDI_CLASS.LRE || first === BIDI_CLASS.RLE || first === BIDI_CLASS.LRO || first === BIDI_CLASS.RLO || first === BIDI_CLASS.PDF) {
      resetFrom ??= index
      glyph.bidiLevel = previous
    } else resetFrom = undefined
    previous = glyph.bidiLevel!
  }
  if (resetFrom !== undefined) for (let index = resetFrom; index < glyphs.length; index++) glyphs[index]!.bidiLevel = glyphs[index]!.bidiBaseLevel ?? paragraphLevel
  let maximum = paragraphLevel, minimumOdd = 126
  for (const glyph of glyphs) {
    maximum = Math.max(maximum, glyph.bidiLevel!)
    if (glyph.bidiLevel! % 2) minimumOdd = Math.min(minimumOdd, glyph.bidiLevel!)
  }
  for (let level = maximum; level >= minimumOdd; level--) for (let start = 0; start < glyphs.length;) {
    if (glyphs[start]!.bidiLevel! < level) { start++; continue }
    let end = start + 1
    while (end < glyphs.length && glyphs[end]!.bidiLevel! >= level) end++
    for (let left = start, right = end - 1; left < right; left++, right--) [glyphs[left], glyphs[right]] = [glyphs[right]!, glyphs[left]!]
    start = end
  }
  return glyphs
}

/** These controls retain source addresses but have no painted width. */
export function documentBidiInvisible(text: string): boolean {
  return text.length > 0 && Array.from(text).every(character => {
    const type = documentBidiClass(character.codePointAt(0)!)
    return type === BIDI_CLASS.BN || type >= BIDI_CLASS.LRE
  })
}
