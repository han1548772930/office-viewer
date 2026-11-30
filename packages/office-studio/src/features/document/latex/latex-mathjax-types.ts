/** Retained MathJax vector data contains no DOM, image or mutable engine handle. */
export type DocumentMathMatrix = readonly [number, number, number, number, number, number]
export interface DocumentMathClip { matrix: DocumentMathMatrix; x: number; y: number; width: number; height: number }
interface DocumentMathPaintBase { matrix: DocumentMathMatrix; clips: readonly DocumentMathClip[] }
export type DocumentMathPaint =
  | DocumentMathPaintBase & { kind: 'path'; path: string; fill: string; stroke: string; strokeWidth: number; linecap: CanvasLineCap; linejoin: CanvasLineJoin }
  | DocumentMathPaintBase & { kind: 'text'; text: string; font: string; fill: string }
export interface DocumentMathVector {
  width: number
  height: number
  baseline: number
  mathml: string
  paints: readonly DocumentMathPaint[]
  byteLength: number
}
