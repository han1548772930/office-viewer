import type { DocumentMathVector } from './latex-mathjax-types'

export type LatexFormulaMode = 'inline' | 'block'
export interface LatexMathmlSource { version: 1; engine: 'mathjax'; engineVersion: '4.1.3'; source: string; mode: LatexFormulaMode; xml: string }
export interface LatexNativeSource {
  version: 1
  source: string
  mode: LatexFormulaMode
  xml: string
  replayable?: boolean
}
export interface LatexFormula {
  latex: string
  mode: LatexFormulaMode
  version: 1
  mathml?: LatexMathmlSource
  native?: LatexNativeSource
}

export function readLatexNativeSource(value: unknown, source: string, mode: LatexFormulaMode): LatexNativeSource | undefined {
  if (typeof value !== 'object' || value === null) return undefined
  const candidate = value as Partial<LatexNativeSource>
  if (candidate.version !== 1 || candidate.source !== source || candidate.mode !== mode
    || typeof candidate.xml !== 'string' || candidate.xml.length === 0 || candidate.xml.length > 1_048_576
    || candidate.replayable !== undefined && typeof candidate.replayable !== 'boolean') return undefined
  return { version: 1, source, mode, xml: candidate.xml, ...(candidate.replayable === false ? { replayable: false } : {}) }
}
export type LatexTextStyle = 'roman' | 'bold' | 'italic' | 'sans' | 'monospace'
export type LatexAccent = 'hat' | 'bar' | 'vec' | 'dot' | 'ddot' | 'overline' | 'underline' | 'overbrace'
export type LatexNode =
  | { type: 'text'; value: string }
  | { type: 'sequence'; children: LatexNode[] }
  | { type: 'space'; em: number }
  | { type: 'styled'; style: LatexTextStyle; value: LatexNode }
  | { type: 'operator'; value: string; large: boolean; limits: boolean }
  | { type: 'fraction'; numerator: LatexNode; denominator: LatexNode }
  | { type: 'sqrt'; value: LatexNode; index?: LatexNode }
  | { type: 'script'; base: LatexNode; sup?: LatexNode; sub?: LatexNode }
  | { type: 'delimited'; left: string; right: string; value: LatexNode }
  | { type: 'accent'; accent: LatexAccent; value: LatexNode }
  | { type: 'matrix'; rows: LatexNode[][]; left: string; right: string }
export interface LatexMetrics { width: number; height: number; baseline: number }
export type LatexPrimitive =
  | { kind: 'text'; x: number; y: number; text: string; font: string }
  | { kind: 'line'; x1: number; y1: number; x2: number; y2: number; width: number }
export interface LatexLayout extends LatexMetrics { primitives: LatexPrimitive[]; math?: { vector: DocumentMathVector; fontSize: number } }
