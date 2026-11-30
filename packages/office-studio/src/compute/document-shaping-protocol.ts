export const DOCUMENT_SHAPING_ENGINE_VERSION = 'harfrust-0.16.2' as const
export const DOCUMENT_SHAPING_NO_PATH = 0xffff_ffff
export interface DocumentShapingVariation { tag: string; value: number }
export interface DocumentShapingParams {
  textUnits: number
  segmentCount: number
  fontBytesLength: number
  faceIndex: number
  fontSizePx: number
  language?: string
  features?: string[]
  variations?: DocumentShapingVariation[]
}
export interface DocumentShapingTask {
  kind: 'documentShaping'
  text: Uint16Array
  /** Source-order, nonoverlapping [startUTF16, lengthUTF16, 0=ltr/1=rtl]. */
  segments: Uint32Array
  fontBytes: Uint8Array
  params: DocumentShapingParams
}
export interface DocumentShapingOutput {
  kind: 'documentShaping'
  engineVersion: typeof DOCUMENT_SHAPING_ENGINE_VERSION
  /** Stride 5: glyph ID, cluster start/end UTF16, input segment, shared path. */
  glyphs: Uint32Array
  /** Stride 4: xAdvance, yAdvance, xOffset, yOffset, in CSS pixels. */
  positions: Float64Array
  pathOffsets: Uint32Array
  /** 0=move, 1=line, 2=quadratic, 3=cubic, 4=close. */
  pathCommands: Uint8Array
  /** Stride 6, Canvas coordinates with downward positive y. */
  pathCoordinates: Float64Array
  glyphCount: number
  pathCount: number
  commandCount: number
  missingGlyphs: number
  missingOutlines: number
  ascender: number
  descender: number
  lineGap: number
}

