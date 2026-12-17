import { DocBlockType } from '../../../domain/document-kinds'
import { documentTableSplitContents } from './document-table-merge-origin'
import type { DocumentBlock } from '../../../domain/model'
import type { DocumentTable } from './document-model'
import { assertDocumentTableRange, documentTableGrid, documentTableWholeRange, expandDocumentTableRange, type DocumentTableCellRange } from './document-table-grid'
import { documentTableCellBlocks } from './document-table-continuations'

export type DocumentTableBlockText = (block: DocumentBlock) => string

function blockText(block: DocumentBlock, projection?: DocumentTableBlockText): string {
  const table = block.metadata.table as DocumentTable | undefined
  if (block.type === DocBlockType.Table && table?.rows) return documentTableValuesToTsv(documentTableTextMatrix(table, undefined, projection))
  return projection ? projection(block) : block.runs.map(run => run.text).join('')
}

/** Covered slots remain empty so copy preserves logical rows/columns and spans. */
export function documentTableTextMatrix(table: DocumentTable, requested?: DocumentTableCellRange, projection?: DocumentTableBlockText): string[][] {
  const grid = documentTableGrid(table), range = requested ?? documentTableWholeRange(grid)
  assertDocumentTableRange(grid, range)
  const selected = expandDocumentTableRange(grid, range)
  return Array.from({ length: selected.endRow - selected.startRow + 1 }, (_, y) =>
    Array.from({ length: selected.endColumn - selected.startColumn + 1 }, (_, x) => {
      const row = selected.startRow + y, column = selected.startColumn + x, owner = grid.cellAt(row, column)!
      return owner.row === row && owner.column === column ? documentTableCellBlocks(owner.cell).map(block => blockText(block, projection)).join('\n') : ''
    }))
}

/** Clipboard rows use the original stream slots when their live partition is still available. */
export function documentTableClipboardMatrix(table: DocumentTable, projection?: DocumentTableBlockText): string[][] {
  const grid = documentTableGrid(table)
  const result = Array.from({ length: grid.rowCount }, () => Array<string>(grid.columnCount).fill(''))
  let occupied: Set<string> | undefined
  for (const owner of grid.anchors) {
    const parts = owner.cell.mergeOrigin && documentTableSplitContents(grid, owner,
      occupied ??= new Set(grid.anchors.map(entry => entry.cell.id)))
    if (parts) {
      parts.forEach((part, index) => {
        const row = owner.row + Math.floor(index / owner.colSpan), column = owner.column + index % owner.colSpan
        result[row]![column] = part.blocks.map(block => blockText(block, projection)).join('\n')
      })
    } else {
      result[owner.row]![owner.column] = documentTableCellBlocks(owner.cell).map(block => blockText(block, projection)).join('\n')
    }
  }
  return result
}

export function documentTableValuesToTsv(values: readonly (readonly string[])[]): string {
  const cell = (text: string) => /[\t\r\n"]/.test(text) ? `"${text.replaceAll('"', '""')}"` : text
  return values.map(row => row.map(cell).join('\t')).join('\n')
}

/** Office TSV quoting keeps embedded newlines, tabs, quotes, and trailing empty cells. */
export function documentTableValuesFromTsv(text: string): string[][] | undefined {
  if (!text.length) return undefined
  const source = text.replace(/\r\n?/g, '\n'), rows: string[][] = [], row: string[] = []
  let value = '', quoted = false, afterQuote = false
  for (let i = 0; i < source.length; i++) {
    const character = source[i]!
    if (quoted) {
      if (character !== '"') value += character
      else if (source[i + 1] === '"') { value += '"'; i++ }
      else { quoted = false; afterQuote = true }
      continue
    }
    if (character === '\t' || character === '\n') {
      row.push(value); value = ''; afterQuote = false
      if (character === '\n') { rows.push([...row]); row.length = 0 }
    } else if (character === '"' && !value && !afterQuote) quoted = true
    else {
      if (afterQuote) throw new TypeError('TSV 引号结束后只能出现分隔符')
      value += character
    }
  }
  if (quoted) throw new TypeError('TSV 单元格引号没有闭合')
  row.push(value); rows.push(row)
  return rows
}
