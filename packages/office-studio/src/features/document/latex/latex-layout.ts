import type { DrawCommand } from '../../../rendering/contracts'
import { compileDocumentMath } from './latex-mathjax'
import { createDocumentMathCanvas } from './latex-math-raster'
import type { LatexLayout } from './latex-types'

type Measure = (text: string, font: string) => number
export interface LatexLayoutOptions { fontSize?: number; measure?: Measure; display?: boolean }

/** MathJax owns TeX syntax, math font advances, stretch assemblies and layout.
 * The optional measure callback remains accepted by older callers; ordinary
 * editor text measurements cannot replace mathematical glyph metrics. */
export function layoutLatexFormula(source: string, options: LatexLayoutOptions = {}): LatexLayout {
  if (options.fontSize !== undefined && (!Number.isFinite(options.fontSize) || options.fontSize <= 0)) throw new RangeError('LaTeX font size must be finite and greater than zero.')
  const fontSize = Math.max(8, Math.min(96, options.fontSize ?? 16)), vector = compileDocumentMath(source, options.display), factor = fontSize / 16
  return { width: vector.width * factor, height: vector.height * factor, baseline: vector.baseline * factor,
    primitives: [], math: { vector, fontSize } }
}

/** Standalone users receive one owned formula bitmap. Document scenes use
 * their explicit bounded raster owner so zoom/theme/print share its lifetime. */
export function latexFormulaDrawCommands(source: string, x: number, baseline: number,
  options: LatexLayoutOptions & { color?: string; host?: Document; ratio?: number; maximumBytes?: number } = {}): { layout: LatexLayout; commands: DrawCommand[]; dispose(): void } {
  const layout = layoutLatexFormula(source, options), math = layout.math!
  const canvas = createDocumentMathCanvas(math.vector, math.fontSize, options.color ?? '#1f2937', options)
  return { layout, commands: [{ kind: 'image', source: canvas, x, y: baseline - layout.baseline, width: layout.width, height: layout.height }],
    dispose() { canvas.width = canvas.height = 1 } }
}
