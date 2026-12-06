import type { DocumentModel, InlineRun } from '../../../domain/model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { documentGlossaryEntries } from '../model/document-glossary'
import { getLatexFormula, LatexFormulaError } from './latex-formula'
import { DocumentMathPreparation, type DocumentMathPreparationOptions } from './latex-math-preparation'
import type { LatexFormula } from './latex-types'

/** Rebuild derivations on a detached export candidate. Dormant linked stories
 * and unreferenced notes remain real author content and are included once. */
export async function prepareDocumentMathExportSources(model: DocumentModel, options: DocumentMathPreparationOptions & { mathWorkerFactory?: () => Worker }): Promise<void> {
  const formulas: { run: InlineRun; formula: LatexFormula }[] = []
  const prepare = (blocks: DocumentModel['blocks']): void => visitDocumentBlocks(blocks, block => {
    for (const run of block.runs) {
      const formula = getLatexFormula(run)
      if (formula && (!formula.native || formula.native.replayable === false)) formulas.push({ run, formula })
    }
  })
  prepare(model.blocks)
  for (const entry of documentStoredBlockHosts(model)) prepare(entry.blocks)
  for (const entry of documentGlossaryEntries(model)) if (entry.nativeIndex === undefined) prepare(entry.blocks)
  if (!formulas.length) return
  const preparation = new DocumentMathPreparation(undefined, options.mathWorkerFactory)
  try {
    preparation.begin()
    for (const { formula } of formulas) preparation.resolve(formula.latex, formula.mode === 'block')
    if (preparation.hasPending) await preparation.prepare(options)
    for (const { run, formula } of formulas) {
      let mathml: LatexFormula['mathml']
      try {
        const vector = preparation.resolve(formula.latex, formula.mode === 'block')
        if (!vector) throw new Error('DOC_MATH_PROTOCOL: 缺少导出公式结果。')
        mathml = { version: 1, engine: 'mathjax', engineVersion: '4.1.3', source: formula.latex, mode: formula.mode, xml: vector.mathml }
      } catch (error) {
        if (!(error instanceof LatexFormulaError)) throw error
      }
      run.metadata = { ...run.metadata, latexFormula: {
        version: 1, latex: formula.latex, mode: formula.mode, ...(formula.native ? { native: formula.native } : {}), ...(mathml ? { mathml } : {}),
      } satisfies LatexFormula }
    }
  } finally {
    preparation.dispose()
  }
}
