import { isRecord } from './protocol.ts'
import { DOCUMENT_BIDI_UNICODE_VERSION, type DocumentBidiOutput, type DocumentBidiParams } from './document-bidi-protocol.ts'
import { DOCUMENT_SHAPING_ENGINE_VERSION, DOCUMENT_SHAPING_NO_PATH, type DocumentShapingOutput, type DocumentShapingParams } from './document-shaping-protocol.ts'
import { isUnsignedCount } from '../platform/wasm/task-protocol.ts'

export type DocumentTextOutputView = Uint8Array | Uint32Array | Float64Array
function complete(view: DocumentTextOutputView): boolean {
  if (!(view.buffer instanceof ArrayBuffer) || view.byteOffset !== 0 || view.byteLength !== view.buffer.byteLength) return false
  try { new Uint8Array(view.buffer, 0, 0); return true } catch { return false }
}
export function documentTextOutputViews(output: DocumentBidiOutput | DocumentShapingOutput): DocumentTextOutputView[] {
  return output.kind === 'documentBidi' ? [output.levels, output.baseLevels, output.paragraphLevels]
    : [output.glyphs, output.positions, output.pathOffsets, output.pathCommands, output.pathCoordinates]
}
export function documentTextOutputBytes(output: DocumentBidiOutput | DocumentShapingOutput): number {
  return documentTextOutputViews(output).reduce((sum, view) => sum + view.byteLength, 0)
}
export function readDocumentBidiOutput(value: unknown, params: DocumentBidiParams, checkValues = false): DocumentBidiOutput | null {
  if (!isRecord(value) || value.kind !== 'documentBidi' || value.unicodeVersion !== DOCUMENT_BIDI_UNICODE_VERSION
    || !(value.levels instanceof Uint8Array) || !(value.baseLevels instanceof Uint8Array) || !(value.paragraphLevels instanceof Uint8Array)
    || value.levels.length !== params.textUnits || value.baseLevels.length !== params.textUnits || value.paragraphLevels.length !== params.paragraphCount
    || ![value.levels, value.baseLevels, value.paragraphLevels].every(complete)) return null
  if (checkValues && (value.levels.some(level => level > 126) || value.baseLevels.some(level => level > 1) || value.paragraphLevels.some(level => level > 1))) return null
  return { kind: 'documentBidi', unicodeVersion: DOCUMENT_BIDI_UNICODE_VERSION, levels: value.levels, baseLevels: value.baseLevels, paragraphLevels: value.paragraphLevels }
}
export function readDocumentShapingOutput(value: unknown, params: DocumentShapingParams, checkValues = false): DocumentShapingOutput | null {
  if (!isRecord(value) || value.kind !== 'documentShaping' || value.engineVersion !== DOCUMENT_SHAPING_ENGINE_VERSION
    || !(value.glyphs instanceof Uint32Array) || !(value.positions instanceof Float64Array) || !(value.pathOffsets instanceof Uint32Array)
    || !(value.pathCommands instanceof Uint8Array) || !(value.pathCoordinates instanceof Float64Array)
    || !isUnsignedCount(value.glyphCount) || !isUnsignedCount(value.pathCount) || !isUnsignedCount(value.commandCount)
    || !isUnsignedCount(value.missingGlyphs) || !isUnsignedCount(value.missingOutlines) || value.missingGlyphs > value.glyphCount
    || value.missingOutlines > value.glyphCount || value.glyphs.length !== value.glyphCount * 5 || value.positions.length !== value.glyphCount * 4
    || value.pathOffsets.length !== value.pathCount + 1 || value.pathCommands.length !== value.commandCount || value.pathCoordinates.length !== value.commandCount * 6
    || ![value.glyphs, value.positions, value.pathOffsets, value.pathCommands, value.pathCoordinates].every(complete)
    || ![value.ascender, value.descender, value.lineGap].every(number => typeof number === 'number' && Number.isFinite(number))) return null
  if (checkValues) {
    if (value.pathOffsets[0] !== 0 || value.pathOffsets[value.pathOffsets.length - 1] !== value.commandCount
      || value.pathCommands.some(command => command > 4) || value.positions.some(number => !Number.isFinite(number))
      || value.pathCoordinates.some(number => !Number.isFinite(number))) return null
    for (let index = 1; index < value.pathOffsets.length; index++) if (value.pathOffsets[index]! < value.pathOffsets[index - 1]!) return null
    for (let index = 0; index < value.glyphs.length; index += 5) {
      const start = value.glyphs[index + 1]!, end = value.glyphs[index + 2]!, segment = value.glyphs[index + 3]!, path = value.glyphs[index + 4]!
      if (start > end || end > params.textUnits || segment >= params.segmentCount || path !== DOCUMENT_SHAPING_NO_PATH && path >= value.pathCount) return null
    }
  }
  return { kind: 'documentShaping', engineVersion: DOCUMENT_SHAPING_ENGINE_VERSION,
    glyphs: value.glyphs, positions: value.positions, pathOffsets: value.pathOffsets, pathCommands: value.pathCommands, pathCoordinates: value.pathCoordinates,
    glyphCount: value.glyphCount, pathCount: value.pathCount, commandCount: value.commandCount,
    missingGlyphs: value.missingGlyphs, missingOutlines: value.missingOutlines, ascender: Number(value.ascender), descender: Number(value.descender), lineGap: Number(value.lineGap) }
}
