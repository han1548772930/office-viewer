import type { DocumentShapingOutput } from '../../../compute/document-shaping-protocol'
import { DOCUMENT_SHAPING_NO_PATH } from '../../../compute/document-shaping-protocol'
import type { LayoutMeasurer, LayoutRect } from './document-layout-types'

export interface DocumentGlyphOutline { commands: Uint8Array; coordinates: Float64Array; start: number; end: number; bounds: LayoutRect }
export interface DocumentShapedPath { outline: DocumentGlyphOutline; x: number; y: number }
export interface DocumentShapedCluster {
  /** True only for browser-owned fallback metrics, never a Rust outline. */
  native?: boolean
  start: number; end: number; width: number; paths: DocumentShapedPath[]
  ascender: number; descender: number
  /** UTF-16 offsets relative to this cluster; x is relative to its visual left.
   * Retargeting a layout glyph to a cell/story/page must not rewrite carets. */
  carets: Array<{ offset: number; x: number }>
}
export interface DocumentShapedText { text: string; direction: 'ltr' | 'rtl'; width: number; clusters: DocumentShapedCluster[]; byteLength: number }
export interface DocumentShapingContext { before: string; after: string }

function outlineBounds(commands: Uint8Array, coordinates: Float64Array, start: number, end: number): LayoutRect {
  let left = Infinity, top = Infinity, right = -Infinity, bottom = -Infinity
  for (let index = start; index < end; index++) {
    const pairs = commands[index] === 2 ? 2 : commands[index] === 3 ? 3 : commands[index] === 4 ? 0 : 1
    for (let pair = 0; pair < pairs; pair++) {
      const x = coordinates[index * 6 + pair * 2]!, y = coordinates[index * 6 + pair * 2 + 1]!
      left = Math.min(left, x); right = Math.max(right, x); top = Math.min(top, y); bottom = Math.max(bottom, y)
    }
  }
  return left === Infinity ? { x: 0, y: 0, width: 0, height: 0 } : { x: left, y: top, width: right - left, height: bottom - top }
}
export function documentShapedText(output: DocumentShapingOutput, text: string, prefixUnits: number, font: string,
  direction: 'ltr' | 'rtl', measurer: LayoutMeasurer): DocumentShapedText {
  const outlines: DocumentGlyphOutline[] = Array.from({ length: output.pathCount }, (_, index) => {
    const start = output.pathOffsets[index]!, end = output.pathOffsets[index + 1]!
    return { commands: output.pathCommands, coordinates: output.pathCoordinates, start, end,
      bounds: outlineBounds(output.pathCommands, output.pathCoordinates, start, end) }
  })
  const clusters = new Map<number, DocumentShapedCluster & { origin: number }>()
  let cursor = 0
  for (let index = 0; index < output.glyphCount; index++) {
    const start = output.glyphs[index * 5 + 1]! - prefixUnits, end = output.glyphs[index * 5 + 2]! - prefixUnits,
      path = output.glyphs[index * 5 + 4]!, advance = output.positions[index * 4]!, x = cursor + output.positions[index * 4 + 2]!, y = output.positions[index * 4 + 3]!
    const cluster = clusters.get(start) ?? { start, end, width: 0, paths: [], ascender: output.ascender, descender: output.descender, carets: [], origin: cursor }
    cluster.width += advance; cluster.end = Math.max(cluster.end, end)
    if (path !== DOCUMENT_SHAPING_NO_PATH && outlines[path]!.start < outlines[path]!.end) cluster.paths.push({ outline: outlines[path]!, x: x - cluster.origin, y })
    clusters.set(start, cluster); cursor += advance
  }
  const segmenter = new Intl.Segmenter(undefined, { granularity: 'grapheme' }), result = [...clusters.values()].sort((a, b) => a.start - b.start)
  for (const cluster of result) {
    const sample = text.slice(cluster.start, cluster.end), boundaries = [...segmenter.segment(sample)].map(part => part.index)
    boundaries.push(sample.length)
    const full = measurer.measure(sample, font, direction)
    cluster.carets = boundaries.map(offset => {
      const fraction = full > 0 ? Math.max(0, Math.min(1, measurer.measure(sample.slice(0, offset), font, direction) / full)) : offset / Math.max(1, sample.length)
      return { offset, x: cluster.width * (direction === 'rtl' ? 1 - fraction : fraction) }
    })
  }
  return { text, direction, width: cursor, clusters: result, byteLength: output.glyphs.byteLength + output.positions.byteLength + output.pathOffsets.byteLength
    + output.pathCommands.byteLength + output.pathCoordinates.byteLength + text.length * 2 + result.reduce((sum, cluster) => sum + cluster.carets.length * 16 + cluster.paths.length * 32 + 64, 0) }
}

/** Match the Rust shaper's bounded eight-codepoint contexts without slicing
 * the full prefix of a long paragraph for every differently styled run. */
export function documentShapingContext(text: string, start: number, end: number): DocumentShapingContext {
  let before = start, after = end
  for (let count = 0; count < 8 && before > 0; count++) {
    before--
    if (before > 0 && text.charCodeAt(before) >= 0xdc00 && text.charCodeAt(before) <= 0xdfff && text.charCodeAt(before - 1) >= 0xd800 && text.charCodeAt(before - 1) <= 0xdbff) before--
  }
  for (let count = 0; count < 8 && after < text.length; count++) {
    const code = text.charCodeAt(after++)
    if (code >= 0xd800 && code <= 0xdbff && after < text.length && text.charCodeAt(after) >= 0xdc00 && text.charCodeAt(after) <= 0xdfff) after++
  }
  return { before: text.slice(before, start), after: text.slice(end, after) }
}
