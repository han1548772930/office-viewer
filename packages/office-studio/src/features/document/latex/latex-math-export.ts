import type { DocumentModel } from '../../../domain/model'
import { visitDocumentBlocks } from '../model/document-structural-blocks'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { getLatexFormula, documentLatexMathmlSource } from './latex-formula'

/** Rebuild derivations on a detached export candidate. Dormant linked stories
 * and unreferenced notes remain real author content and are included once. */
export function prepareDocumentMathExportSources(model: DocumentModel): void {
  const prepare = (blocks: DocumentModel['blocks']): void => visitDocumentBlocks(blocks, block => {
    for (const run of block.runs) {
      const formula = getLatexFormula(run)
      if (formula) run.metadata = { ...run.metadata, latexFormula: { ...formula, mathml: documentLatexMathmlSource(formula.latex, formula.mode) } }
    }
  })
  prepare(model.blocks)
  for (const entry of documentStoredBlockHosts(model)) prepare(entry.blocks)
}
