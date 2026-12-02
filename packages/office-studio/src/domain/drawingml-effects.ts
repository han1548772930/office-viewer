import type { SheetShapeFill } from './sheet-shapes.ts'

export type DrawingMLEffectKind = 'cont' | 'effect' | 'alphaBiLevel' | 'alphaCeiling' | 'alphaFloor' | 'alphaInv' | 'alphaMod' | 'alphaModFix' | 'alphaOutset' | 'alphaRepl'
  | 'biLevel' | 'blend' | 'blur' | 'clrChange' | 'clrRepl' | 'duotone' | 'fill' | 'fillOverlay' | 'glow' | 'grayscl' | 'hsl' | 'innerShdw' | 'lum'
  | 'outerShdw' | 'prstShdw' | 'reflection' | 'relOff' | 'softEdge' | 'tint' | 'xfrm'
/** Namespace-free instructions. Coordinates are CSS pixels, angles degrees,
 * percentages ratios. The shared v1 schema owns keys, defaults and budgets. */
export interface DrawingMLEffect {
  kind: DrawingMLEffectKind
  attributes: Record<string, string | number | boolean>
  colors?: Array<{ color: string; opacity: number }>
  fill?: SheetShapeFill
  children?: DrawingMLEffect[]
}
export interface DrawingMLEffectGraph extends DrawingMLEffect { kind: 'cont'; children: DrawingMLEffect[] }
export type DrawingMLEffectSource = 'fill' | 'line' | 'fillLine' | 'children'
