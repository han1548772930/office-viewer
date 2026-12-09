import { describe, expect, test } from 'vitest'
import type { FPdfPage } from '../src/api/pdf-facade.ts'
import { getPdfLists, getPdfParagraphs, getPdfTables, insertPdfList, insertPdfParagraph, insertPdfTable } from '../src/api/pdf-structured-content.ts'
import { tableCellAtPoint, tableCellFrameCommands } from '../src/components/pdf/pdf-content-interaction.ts'
import { normalizeContentObject, rotateContentBounds, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { applyPdfObjectReplacements, pdfObjectReplacementTargets } from '../src/features/pdf/pdf-content-replacement.ts'
import { newPdfTable, normalizePdfStructuredContent } from '../src/features/pdf/pdf-structured-content.ts'
import { mergePdfTableCells } from '../src/features/pdf/pdf-table-structure.ts'

type AuthorPage = Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'moveContentObject' | 'removeContentObject'>

function fixture() {
  const objects: PdfContentObject[] = []
  let editable = true, updates = 0
  const page: AuthorPage = {
    getGeometry: () => ({ id: 'page', sourceIndex: null, width: 400, height: 600, rotation: 90 }),
    getContentObjects: () => objects,
    addContentObject(input, options) {
      if (!editable) return null
      const id = options?.id ?? `object-${objects.length + 1}`
      objects.splice(options?.index ?? objects.length, 0, { ...normalizeContentObject(input), id, basisRotation: 90 })
      return id
    },
    updateContentObject(id, patch) {
      if (!editable) return false
      const index = objects.findIndex(object => object.id === id), current = objects[index]!
      objects[index] = { ...current, ...normalizeContentObject({ ...current, ...patch }) }
      updates++
      return true
    },
    moveContentObject: () => false,
    removeContentObject: id => objects.splice(objects.findIndex(object => object.id === id), 1).length === 1,
  }
  return { page, objects, lock: () => { editable = false }, updates: () => updates }
}

describe('authorable PDF paragraphs, lists, and tables', () => {
  test('paragraph edits use stable records and the owning page command', () => {
    const { page, lock, updates } = fixture()
    const paragraph = insertPdfParagraph(page, { id: 'story', text: 'Heading', left: 54, top: 40, width: 200 })
    paragraph.appendBlock({ id: 'intro', text: 'Intro', style: { spacingAfter: 6 }, textStyle: { fill: '#36f', underline: true } })
    paragraph.moveBlock('intro', 0).setBlockText('intro', 'Revised intro')
    expect(updates()).toBe(3)
    expect(getPdfParagraphs(page).map(element => element.getId())).toEqual(['story'])
    expect(paragraph.getBlocks()).toMatchObject([
      { id: 'intro', text: 'Revised intro', style: { spacingAfter: 6 }, textStyle: { fill: [.2, .4, 1], underline: true } },
      { id: 'paragraph-1', text: 'Heading' },
    ])
    expect(paragraph.getTransform().width).toBeCloseTo(200)
    expect(Object.isFrozen(paragraph.getBlocks()[0]?.textStyle)).toBe(true)
    lock()
    expect(() => paragraph.setBlockText('intro', 'Denied')).toThrow(/not accepted/)
    expect(paragraph.getBlocks()[0]?.text).toBe('Revised intro')
    expect(updates()).toBe(3)
  })

  test('list reordering and level edits keep descendants attached and renumber in one operation', () => {
    const { page, updates } = fixture()
    const list = insertPdfList(page, { text: 'First', kind: 'ordered', preset: 'orderedMultilevel' })
    list.appendItem({ id: 'child', text: 'Nested', level: 1 }).appendItem({ id: 'next', text: 'Next' })
    list.moveItem('item-1', 'down')
    expect(list.getItems().map(({ id, level }) => [id, level])).toEqual([['next', 0], ['item-1', 0], ['child', 1]])
    list.changeItemLevel('item-1', 1)
    expect(updates()).toBe(4)
    expect(list.getItems().map(({ id, level }) => [id, level])).toEqual([['next', 0], ['item-1', 1], ['child', 2]])
    expect(() => list.changeItemLevel('next', 1)).toThrow(/level/)
    list.removeItem('item-1').setStartNumber(7)
    expect(getPdfLists(page)[0]?.getData().body).toMatchObject({ startNumber: 7, items: [{ id: 'next', level: 0 }, { id: 'child', level: 1 }] })
    list.setPreset('unorderedSquare')
    expect(list.getData().body).toMatchObject({ listKind: 'unordered', preset: 'unorderedSquare', startNumber: 1 })
  })

  test('shared table operations retain cell identity, merge coverage, and physical track dimensions', () => {
    const { page, updates } = fixture()
    const table = insertPdfTable(page, { rowCount: 2, columnCount: 2, width: 240, height: 100, cellTexts: ['A', 'B', 'C', 'D'] })
    const covered = table.getCell(0, 1)
    covered.setStyle({ verticalAlign: 'middle', padding: { top: 1, right: 2, bottom: 3, left: 4 } })
    table.merge({ top: 0, left: 0, bottom: 0, right: 1 })
    expect(table.getCell(0, 1).getText()).toBe('A')
    expect(covered.getText()).toBe('B')
    table.setRowHeight(0, 70)
    expect(table.getTransform().height).toBeCloseTo(120)
    expect(table.getData().body.rowSizes).toEqual([70, 50])
    table.insertRow(0)
    expect(table.getData().body.rowSizes).toEqual([60, 70, 50])
    expect(table.getCell(1, 1).getText()).toBe('A')
    table.split(1, 1)
    expect(table.getCell(1, 1).getId()).toBe(covered.getId())
    expect(table.getCell(1, 1).getStyle()).toMatchObject({ verticalAlign: 'middle', padding: { bottom: 3 } })
    expect(getPdfTables(page)[0]?.getRowCount()).toBe(3)
    expect(updates()).toBe(5)
    expect(() => table.merge({ top: 0, left: 0, bottom: 3, right: 1 })).toThrow(/outside/)
    expect(() => newPdfTable(101, 100)).toThrow(/10000/)
  })

  test('search replacement updates the bodies without rewriting merged hidden cell text', () => {
    const { page, objects } = fixture()
    insertPdfParagraph(page, { text: 'Published paragraph' })
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 2, cellTexts: ['Published cell', 'Hidden cell'] })
    table.merge({ top: 0, left: 0, bottom: 0, right: 1 })
    expect(pdfObjectReplacementTargets(objects)).toEqual([{ id: '1', text: 'Published paragraph' }, { id: '2', text: 'Published cell' }])
    const replaced = applyPdfObjectReplacements(objects, new Map([['1', 'Updated paragraph'], ['2', 'Updated cell']]))
    expect(replaced[0]?.body).toMatchObject({ blocks: [{ id: 'paragraph-1', text: 'Updated paragraph' }] })
    expect(replaced[1]?.body).toMatchObject({ cells: [{ id: 'cell-1', text: 'Updated cell' }, { id: 'cell-2', text: 'Hidden cell' }] })
    expect(replaced[1]?.bounds).toEqual(objects[1]?.bounds)
    expect(table.getCell(0, 0).getText()).toBe('Published cell')
  })

  test('Canvas selection projects nonuniform tracks through page and object rotation', () => {
    const body = normalizePdfStructuredContent(mergePdfTableCells({
      ...newPdfTable(2, 2), rowSizes: [2, 1], columnSizes: [1, 3],
    }, { top: 0, left: 0, bottom: 0, right: 1 }))
    const source = [.2, .1, .7, .5] as const
    const bounds = rotateContentBounds(source, 0, 90)
    const table: PdfContentObject = { ...normalizeContentObject({ kind: 'table', body, bounds }), id: 'table', basisRotation: 0 }
    expect(tableCellAtPoint(table, { x: .52, y: .65 }, 500, 300, 90)).toEqual({ row: 1, column: 1 })
    expect(tableCellAtPoint(table, { x: .82, y: .65 }, 500, 300, 90)).toEqual({ row: 0, column: 0 })
    expect(tableCellAtPoint(table, { x: .45, y: .65 }, 500, 300, 90)).toBeUndefined()
    const turned = { ...table, angle: 37 }
    const frame = tableCellFrameCommands(turned, bounds, { row: 0, column: 1 }, 500, 300, 90, '#0af', 'transparent')[0]
    if (frame?.kind !== 'polygon') throw new Error('Expected an outline spanning the merged table cells')
    const middle = frame.points.reduce(({ x, y }, point) => ({ x: x + point.x / 2000, y: y + point.y / 1200 }), { x: 0, y: 0 })
    expect(tableCellAtPoint(turned, middle, 500, 300, 90)).toEqual({ row: 0, column: 0 })
  })
})
