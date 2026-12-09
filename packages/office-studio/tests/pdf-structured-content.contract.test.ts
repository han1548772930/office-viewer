import { describe, expect, test } from 'vitest'
import type { FPdfPage } from '../src/api/pdf-facade.ts'
import { getPdfLists, getPdfParagraphs, getPdfTables, insertPdfList, insertPdfParagraph, insertPdfTable } from '../src/api/pdf-structured-content.ts'
import { tableCellAtPoint, tableCellFrameCommands } from '../src/components/pdf/pdf-content-interaction.ts'
import { normalizeContentObject, rotateContentBounds, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { applyPdfObjectReplacements, pdfObjectReplacementTargets } from '../src/features/pdf/pdf-content-replacement.ts'
import { newPdfTable, normalizePdfStructuredContent } from '../src/features/pdf/pdf-structured-content.ts'
import { changePdfTableAxis, mergePdfTableCells } from '../src/features/pdf/pdf-table-structure.ts'

type AuthorPage = Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'moveContentObject' | 'removeContentObject'>

function fixture() {
  const objects: PdfContentObject[] = []
  let editable = true, updates = 0, removals = 0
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
    removeContentObject(id) {
      const index = objects.findIndex(object => object.id === id)
      if (!editable || index < 0) return false
      objects.splice(index, 1)
      removals++
      return true
    },
  }
  return { page, objects, lock: () => { editable = false }, updates: () => updates, removals: () => removals }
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

  test('list Enter exits through one owning command, search retains paragraph state, and locked edits are rejected', () => {
    const { page, objects, lock, updates } = fixture()
    const list = insertPdfList(page, { text: '', kind: 'ordered', preset: 'orderedDecimalDot' })
    const id = list.getItems()[0]!.id
    expect(list.enterItem(id, 0)).toBe(id)
    expect(updates()).toBe(1)
    expect(list.getItems()).toMatchObject([{ id, text: '', level: 0, paragraph: true }])
    list.setItemText(id, 'Ordinary paragraph')
    const next = list.enterItem(id, 'Ordinary'.length)
    expect(list.getItems()).toMatchObject([
      { id, text: 'Ordinary', level: 0, paragraph: true },
      { id: next, text: ' paragraph', level: 0, paragraph: true },
    ])
    const replaced = applyPdfObjectReplacements(objects, new Map([['1', 'Search result']]))
    expect(replaced[0]!.body).toMatchObject({ items: [
      { id, text: 'Search result', paragraph: true }, { id: next, text: ' paragraph', paragraph: true },
    ] })
    list.setItemParagraph(next, false)
    expect(list.getItems()[1]).not.toHaveProperty('paragraph')
    expect(updates()).toBe(4)
    lock()
    expect(() => list.setItemParagraph(next, true)).toThrow(/not accepted/)
    expect(list.getItems()[1]).not.toHaveProperty('paragraph')
    expect(updates()).toBe(4)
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

  test('table Facade navigation commits only the final-cell row insertion and rejects it when locked', () => {
    const { page, lock, updates } = fixture()
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 2, cellTexts: ['A', 'B'] })
    expect(table.navigateCell(0, 0, 'forward').getText()).toBe('B')
    expect(table.navigateCell(0, 0, 'backward').getText()).toBe('A')
    expect(updates()).toBe(0)
    const newCell = table.navigateCell(0, 1, 'forward')
    expect(table.getRowCount()).toBe(2)
    expect(newCell.getId()).toBe(table.getCell(1, 0).getId())
    expect(updates()).toBe(1)
    lock()
    expect(() => table.navigateCell(1, 1, 'forward')).toThrow(/not accepted/)
    expect(table.getRowCount()).toBe(2)
    expect(updates()).toBe(1)
  })

  test('paragraph and list split Facades preserve content and publish one edit each', () => {
    const { page, lock, updates } = fixture()
    const paragraph = insertPdfParagraph(page, { text: 'OneTwo' })
    const paragraphId = paragraph.splitBlock('paragraph-1', 3)
    expect(paragraph.getBlocks().map(block => [block.id, block.text])).toEqual([['paragraph-1', 'One'], [paragraphId, 'Two']])
    const list = insertPdfList(page, { text: 'FirstSecond', kind: 'ordered', preset: 'orderedDecimalDot' })
    const itemId = list.splitItem('item-1', 5)
    expect(list.getItems().map(item => [item.id, item.text, item.level])).toEqual([['item-1', 'First', 0], [itemId, 'Second', 0]])
    expect(updates()).toBe(2)
    lock()
    expect(() => paragraph.splitBlock(paragraphId, 0)).toThrow(/not accepted/)
    expect(() => list.splitItem(itemId, 0)).toThrow(/not accepted/)
    expect(paragraph.getBlocks()).toHaveLength(2)
    expect(list.getItems()).toHaveLength(2)
    expect(updates()).toBe(2)
  })

  test.each(['row', 'column'] as const)('removing the final table %s invokes one object deletion without a property edit', axis => {
    const { page, updates, removals } = fixture()
    const table = insertPdfTable(page, { rowCount: axis === 'row' ? 1 : 2, columnCount: axis === 'column' ? 1 : 2 })
    const cell = table.getCell(0, 0)
    if (axis === 'row') table.removeRow(0)
    else table.removeColumn(0)
    expect(page.getContentObjects()).toHaveLength(0)
    expect(updates()).toBe(0)
    expect(removals()).toBe(1)
    expect(() => table.getData()).toThrow(/no longer exists/)
    expect(() => cell.getText()).toThrow(/no longer exists/)
  })

  test('invalid final-axis indices and rejected removal leave the table intact', () => {
    const { page, lock, updates, removals } = fixture()
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 1, cellTexts: ['Keep me'] })
    expect(() => table.removeRow(1)).toThrow(/outside/)
    expect(() => table.removeColumn(-1)).toThrow(/outside/)
    lock()
    expect(() => table.removeRow(0)).toThrow(/not accepted/)
    expect(() => table.removeColumn(0)).toThrow(/not accepted/)
    expect(table.getCell(0, 0).getText()).toBe('Keep me')
    expect(updates()).toBe(0)
    expect(removals()).toBe(0)
  })

  test('table navigation returns the planned cell identity when a command listener inserts another row', () => {
    const { page, objects } = fixture()
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 1 })
    const update = page.updateContentObject
    page.updateContentObject = (id, patch) => {
      const accepted = update(id, patch)
      const current = objects.find(object => object.id === id)!
      if (accepted && current.body?.kind === 'table') {
        objects[objects.indexOf(current)] = { ...current, body: changePdfTableAxis(current.body, 'row', 0, 'insert') }
      }
      return accepted
    }
    const cell = table.navigateCell(0, 0, 'forward')
    expect(table.getRowCount()).toBe(3)
    expect(cell.getId()).toBe(table.getCell(2, 0).getId())
    expect(cell.getId()).not.toBe(table.getCell(1, 0).getId())
  })

  test('cell update callbacks cannot overwrite reentrant content or change the stable cell identity', () => {
    const { page, updates } = fixture()
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 2, cellTexts: ['A', 'B'] })
    const id = table.getCell(0, 0).getId()
    expect(() => table.updateCell(id, cell => ({ ...cell, id: 'replacement' }))).toThrow(/identity/)
    expect(updates()).toBe(0)
    expect(() => table.updateCell(id, cell => {
      table.getCell(0, 1).setText('Concurrent change')
      return { ...cell, text: 'Stale change' }
    })).toThrow(/changed while preparing/)
    expect(table.getCell(0, 0).getText()).toBe('A')
    expect(table.getCell(0, 1).getText()).toBe('Concurrent change')
    expect(updates()).toBe(1)
  })

  test('normalized structured edits publish only changed fields to the page command', () => {
    const { page } = fixture()
    const paragraph = insertPdfParagraph(page, { text: 'Initial' })
    const update = page.updateContentObject
    let keys: string[] = []
    page.updateContentObject = (id, patch) => {
      keys = Object.keys(patch)
      expect(Object.isFrozen(patch)).toBe(true)
      expect(patch.image).toBeUndefined()
      expect(patch.bounds).toBeUndefined()
      return update(id, patch)
    }
    paragraph.setBlockText('paragraph-1', 'Changed')
    expect(keys).toEqual(['body'])
    expect(paragraph.getBlocks()[0]!.text).toBe('Changed')
  })

  test('JavaScript callers cannot turn an unknown list move direction into a downward edit', () => {
    const { page, updates } = fixture()
    const list = insertPdfList(page, { text: 'First', kind: 'ordered', preset: 'orderedDecimalDot' })
    list.appendItem({ id: 'next', text: 'Next' })
    expect(() => list.moveItem('item-1', 'sideways' as 'up')).toThrow(/direction/)
    expect(list.getItems().map(item => item.text)).toEqual(['First', 'Next'])
    expect(updates()).toBe(1)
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
