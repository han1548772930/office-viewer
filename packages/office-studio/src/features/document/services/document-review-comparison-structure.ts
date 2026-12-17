import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { tableForBlock } from '../model/document-model'
import { documentTableGrid } from '../model/document-table-grid'
import { documentComparisonParagraphProperties, documentComparisonTableCellProperties, documentComparisonTableProperties,
  documentComparisonTableRowProperties } from './document-review-comparison-properties'

export interface ComparisonParagraphPair {
  block: DocumentBlock
  revised: DocumentBlock
  containingTables: readonly DocumentBlock[]
}

export function unsupportedComparisonContent(): Error { return new Error('此文档含有尚不能保真比较或合并的非行内正文，例如字段、评论或嵌入对象。') }

function checkBlock(block: DocumentBlock): void {
  if (block.type !== DocBlockType.Paragraph && block.type !== DocBlockType.Heading && block.type !== DocBlockType.Table
    || block.children?.length || block.columns || block.list || block.checklist || block.sectionBreak
    || block.metadata.nativeFieldSource || block.metadata.nativeComplexInlineBreak || block.metadata.officeTableStaleSource
    || readOfficeEmbeddedDocBlock(block.metadata)) throw unsupportedComparisonContent()
}

/** The table branch of ComparisonOptions.getTables in ONLYOFFICE sdkjs
 * (onlyoffice-web-comp 99dbe25, word/sdk-all.js) descends into the cell content.
 * Reuse the same revision operations for existing paragraph IDs once both
 * files agree on table, row and cell properties and paragraph structure. */
export function pairDocumentComparisonParagraphs(original: DocumentModel, revised: DocumentModel, blockBudget: number): ComparisonParagraphPair[] {
  const found: ComparisonParagraphPair[] = []
  const leftIds = new Set<string>(), rightIds = new Set<string>()
  let remaining = blockBudget
  const spend = (count: number) => {
    if ((remaining -= count) < 0) throw new RangeError('文档比较超过正文和表格结构预算。')
  }
  function visit(left: readonly DocumentBlock[], right: readonly DocumentBlock[], containingTables: readonly DocumentBlock[], parent: string) {
    if (containingTables.length > 12) throw new RangeError('文档比较超过嵌套表格深度预算。')
    if (left.length !== right.length) throw new Error(`${parent}的段落数量不同，尚不能保存段落结构修订。`)
    spend(left.length)
    for (const [index, block] of left.entries()) {
      const other = right[index]!, label = `${parent}第 ${index + 1} 段`
      checkBlock(block); checkBlock(other)
      if (!block.id || !other.id || leftIds.has(block.id) || rightIds.has(other.id)) throw new Error('比较段落的标识无效。')
      leftIds.add(block.id); rightIds.add(other.id)
      if (!equivalentModelData(documentComparisonParagraphProperties(original, block), documentComparisonParagraphProperties(revised, other))) {
        throw new Error(`${label}的结构或段落格式不同。`)
      }
      if (block.type !== DocBlockType.Table) { found.push({ block, revised: other, containingTables }); continue }
      const leftTable = tableForBlock(block), rightTable = tableForBlock(other)
      if (!leftTable || !rightTable || block.runs.length || other.runs.length) throw unsupportedComparisonContent()
      const mismatch = () => new Error(`${label}的表格结构或格式不同。`)
      const aRows = leftTable.rows, bRows = rightTable.rows
      if (aRows.length !== bRows.length) throw mismatch()
      spend(aRows.length)
      for (const [rowIndex, row] of aRows.entries()) {
        if (row.cells.length !== bRows[rowIndex]!.cells.length) throw mismatch()
        spend(row.cells.length)
      }
      if (!equivalentModelData(documentComparisonTableProperties(leftTable), documentComparisonTableProperties(rightTable))) throw mismatch()
      const aGrid = documentTableGrid(leftTable), bGrid = documentTableGrid(rightTable), nested = [...containingTables, block]
      if (aGrid.columnCount !== bGrid.columnCount) throw mismatch()
      for (const [rowIndex, row] of aRows.entries()) {
        if (!equivalentModelData(documentComparisonTableRowProperties(leftTable, rowIndex), documentComparisonTableRowProperties(rightTable, rowIndex))) throw mismatch()
        for (const [cellIndex, cell] of row.cells.entries()) {
          // The same logical grid can have different compact cell order after a snapshot import.
          const { column } = aGrid.storedCell(rowIndex, cellIndex)!
          const other = bGrid.cellAt(rowIndex, column)
          if (!other || other.row !== rowIndex || other.column !== column) throw mismatch()
          const otherCell = other.cell
          if ([cell, otherCell].some(({ style }) => style.nativeContinuationContent || style.univerBodyOmittedCell)) {
            throw unsupportedComparisonContent()
          }
          if (!equivalentModelData(documentComparisonTableCellProperties(cell), documentComparisonTableCellProperties(otherCell))) throw mismatch()
          visit(cell.blocks, otherCell.blocks, nested, `${label}表格的第 ${rowIndex + 1} 行第 ${column + 1} 格`)
        }
      }
    }
  }
  visit(original.blocks, revised.blocks, [], '正文')
  return found
}
