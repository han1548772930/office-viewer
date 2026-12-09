import { describe, expect, test } from 'vitest'
import { newPdfTable, normalizePdfStructuredContent, type PdfTableContent } from '../src/features/pdf/pdf-structured-content.ts'
import { changePdfTableAxis, mergePdfTableCells, navigatePdfTableCell } from '../src/features/pdf/pdf-table-structure.ts'

describe('PDF table navigation following Univer Docs table commands', () => {
  test('Tab and Shift+Tab visit each visible anchor once across horizontal and vertical merges', () => {
    let table = newPdfTable(3, 3, ['A', 'hidden B', 'C', 'hidden D', 'hidden E', 'F', 'G', 'H', 'I'])
    table = mergePdfTableCells(table, { top: 0, left: 0, bottom: 1, right: 1 })
    table = normalizePdfStructuredContent(table) as PdfTableContent
    const positions = [{ row: 0, column: 0 }, { row: 0, column: 2 }, { row: 1, column: 2 },
      { row: 2, column: 0 }, { row: 2, column: 1 }, { row: 2, column: 2 }]
    for (let index = 0; index < positions.length - 1; index++) {
      const next = navigatePdfTableCell(table, positions[index]!, 'forward')
      expect(next.table).toBe(table)
      expect(next.cell).toEqual(positions[index + 1])
      expect(navigatePdfTableCell(table, positions[index + 1]!, 'backward').cell).toEqual(positions[index])
    }
    expect(navigatePdfTableCell(table, { row: 1, column: 1 }, 'forward').cell).toEqual({ row: 0, column: 2 })
    expect(navigatePdfTableCell(table, { row: 1, column: 1 }, 'backward')).toEqual({ table, cell: positions[0] })
    expect(table.cells.slice(0, 5).map(cell => cell.text)).toEqual(['A', 'hidden B', 'C', 'hidden D', 'hidden E'])
  })

  test('Tab from the final merged cell creates one candidate row without changing the source table', () => {
    const table = normalizePdfStructuredContent(mergePdfTableCells(newPdfTable(2, 3), {
      top: 1, left: 0, bottom: 1, right: 2,
    })) as PdfTableContent
    const next = navigatePdfTableCell(table, { row: 1, column: 0 }, 'forward')
    expect(table.rowCount).toBe(2)
    expect(next.cell).toEqual({ row: 2, column: 0 })
    expect(next.table.rowCount).toBe(3)
    expect(next.table.cells.slice(0, 6)).toEqual(table.cells)
    expect(next.table.cells.slice(6).map(cell => cell.text)).toEqual(['', '', ''])
    expect(new Set(next.table.cells.map(cell => cell.id)).size).toBe(9)
    expect(next.table.merges).toEqual(table.merges)
    expect(normalizePdfStructuredContent(next.table)).toMatchObject({ rowCount: 3, columnCount: 3 })
  })

  test('first-cell backward navigation keeps selection and capacity failure publishes no partial row', () => {
    const table = normalizePdfStructuredContent(newPdfTable(100, 100)) as PdfTableContent
    expect(navigatePdfTableCell(table, { row: 0, column: 0 }, 'backward')).toEqual({ table, cell: { row: 0, column: 0 } })
    expect(() => navigatePdfTableCell(table, { row: 99, column: 99 }, 'forward')).toThrow(/10000/)
    expect(table.cells).toHaveLength(10_000)
    expect(table.rowCount).toBe(100)
    expect(() => navigatePdfTableCell(table, { row: -1, column: 0 }, 'forward')).toThrow(/outside/)
    expect(() => navigatePdfTableCell(table, { row: 0, column: .5 }, 'forward')).toThrow(/outside/)
    expect(() => changePdfTableAxis(table, 'diagonal' as 'row', 0, 'insert')).toThrow(/Invalid/)
    expect(() => changePdfTableAxis(table, 'row', 0, 'swap' as 'insert')).toThrow(/Invalid/)
  })

  test('insertion before a selected merged region shifts the anchor and retains covered cell data', () => {
    const table = mergePdfTableCells(newPdfTable(2, 2, ['A', 'B', 'C', 'D']), { top: 0, left: 0, bottom: 1, right: 1 })
    const withRow = changePdfTableAxis(table, 'row', 0, 'insert')
    const next = changePdfTableAxis(withRow, 'column', 0, 'insert')
    expect(next.merges).toEqual([{ top: 1, left: 1, bottom: 2, right: 2 }])
    expect([next.cells[4], next.cells[5], next.cells[7], next.cells[8]]).toEqual(table.cells)
    expect(navigatePdfTableCell(next, { row: 1, column: 0 }, 'forward').cell).toEqual({ row: 1, column: 1 })
    expect(navigatePdfTableCell(next, { row: 1, column: 1 }, 'forward').cell).toEqual({ row: 2, column: 0 })
  })
})
