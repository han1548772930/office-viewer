import { describe, expect, test } from 'vitest'
import type { FPdfPage } from '../src/api/pdf-facade.ts'
import { PdfTextAnchor, getPdfTextBoxes, insertPdfTextBox, getPdfLists, getPdfParagraphs, getPdfTables, insertPdfList, insertPdfParagraph, insertPdfTable } from '../src/api/pdf-structured-content.ts'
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

function expectPlacement(actual: Readonly<{ left: number; top: number; width: number; height: number }>, expected: Readonly<{ left: number; top: number; width: number; height: number }>) {
  for (const key of ['left', 'top', 'width', 'height'] as const) expect(actual[key]).toBeCloseTo(expected[key])
}

describe('authorable PDF paragraphs, lists, and tables', () => {
  test('insertion applies paragraph resizeShape and list none without changing legacy omitted fields', () => {
    const { page } = fixture()
    page.getGeometry = () => ({ id: 'page', sourceIndex: null, width: 400, height: 600, rotation: 0 })
    const paragraph = insertPdfParagraph(page, { text: 'Paragraph' }), list = insertPdfList(page, { text: 'List', kind: 'ordered', preset: 'orderedDecimalDot' })
    expect(paragraph.getData()).toMatchObject({ autoFit: 'resizeShape', autoFitMinHeight: expect.closeTo(54, 10) })
    expect(list.getData()).toMatchObject({ autoFit: 'none' })
    expect(insertPdfParagraph(page, { text: 'Explicit', autoFit: 'none', autoFitMinHeight: 0 }).getData())
      .toMatchObject({ autoFit: 'none', autoFitMinHeight: 0 })
    expect(insertPdfTextBox(page, { text: 'Simple' }).getData().autoFit).toBeUndefined()
    const legacy = normalizeContentObject({ kind: 'paragraph', bounds: [.1, .1, .8, .3],
      body: { kind: 'paragraph', blocks: [{ id: 'old', text: 'Legacy' }] } })
    expect(Object.hasOwn(legacy, 'autoFit')).toBe(false)
    expect(Object.hasOwn(legacy, 'autoFitMinHeight')).toBe(false)
    expect(() => normalizeContentObject({ ...legacy, autoFit: 'unknown' as never })).toThrow()
    expect(() => normalizeContentObject({ ...legacy, autoFitMinHeight: NaN })).toThrow()
  })
  test('new text uses fixed-version defaults while explicit authors and legacy objects retain their styles', () => {
    const { page } = fixture()
    const text = insertPdfTextBox(page, { text: 'New text' })
    const paragraph = insertPdfParagraph(page, { text: 'New paragraph' })
    const list = insertPdfList(page, { text: 'New list', kind: 'ordered', preset: 'orderedDecimalDot' })
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 1, cellTexts: ['New cell'] })
    for (const element of [text, paragraph, list, table]) {
      expect(element.getData()).toMatchObject({ fontName: 'Arial', fontSize: 12, textColor: [17 / 255, 17 / 255, 17 / 255] })
    }
    text.setText('Edited text').setTextStyle({ italic: true })
    expect(text.getData()).toMatchObject({ fontName: 'Arial', textColor: [17 / 255, 17 / 255, 17 / 255], italic: true })
    const custom = insertPdfTextBox(page, { text: 'Author', fontFamily: 'Courier', fontSize: 18, fill: '#369', bold: false })
    expect(custom.getData()).toMatchObject({ fontName: 'Courier', fontSize: 18, textColor: [.2, .4, .6], bold: false })
    const customTable = insertPdfTable(page, { rowCount: 1, columnCount: 1, fontFamily: 'Times-Roman', fill: '#000000',
      defaultCellStyle: { fontFamily: 'Courier', fontColor: '#ff0000' } })
    expect(customTable.getData()).toMatchObject({ fontName: 'Times-Roman', textColor: [0, 0, 0],
      body: { defaultCellStyle: { fontFamily: 'Courier', fontColor: [1, 0, 0] } } })
    const legacyId = page.addContentObject({ kind: 'text', text: 'Legacy', bounds: [.1, .1, .4, .3] })!
    const legacy = getPdfTextBoxes(page).find(box => box.getId() === legacyId)!
    legacy.setText('Legacy edit')
    expect(legacy.getData()).toMatchObject({ fontName: 'Helvetica', fontSize: 12, textColor: [0, 0, 0] })
  })

  test('omitted Facade coordinates use the fixed physical-page insertion frames', () => {
    const { page } = fixture()
    page.getGeometry = () => ({ id: 'page', sourceIndex: null, width: 400, height: 600, rotation: 0 })
    const text = insertPdfTextBox(page, { text: 'Text' })
    expectPlacement(text.getTransform(), { left: 134, top: 144, width: 132, height: 33 })
    const paragraph = insertPdfParagraph(page, { text: 'Paragraph' })
    expectPlacement(paragraph.getTransform(), { left: 36, top: 192, width: 328, height: 54 })
    const list = insertPdfList(page, { text: 'List', kind: 'ordered', preset: 'orderedDecimalDot' })
    expectPlacement(list.getTransform(), { left: 65, top: 144, width: 270, height: 135 })
    const table = insertPdfTable(page, { rowCount: 3, columnCount: 4 })
    expectPlacement(table.getTransform(), { left: 56, top: 168, width: 288, height: 81 })
    const overridden = insertPdfTextBox(page, { text: 'Explicit', left: 0, height: 18 })
    expectPlacement(overridden.getTransform(), { left: 0, top: 144, width: 132, height: 18 })
  })

  test('rotated Facade defaults match the pending Canvas frame while explicit displayed points remain accepted', () => {
    const { page } = fixture()
    const text = insertPdfTextBox(page, { text: 'Rotated' })
    const transform = text.getTransform()
    expect(transform.left).toBeCloseTo(423)
    expect(transform.top).toBeCloseTo(134)
    expect(transform.width).toBeCloseTo(33)
    expect(transform.height).toBeCloseTo(132)
    const explicit = insertPdfTextBox(page, { text: 'Explicit', left: 60, top: 20, width: 120, height: 48 })
    expectPlacement(explicit.getTransform(), { left: 60, top: 20, width: 120, height: 48 })
  })

  test('modern table creation keeps defaults with options-only input and persists authored inheritance', () => {
    const { page } = fixture()
    const optionsOnly = insertPdfTable(page, { rowCount: 1, columnCount: 1, options: { firstRow: true, bandRow: false } })
    expect(optionsOnly.getTheme()).toEqual({ styleId: 'univerPrimaryPlainGrid', options: { firstRow: true, bandRow: false } })
    const presetOnly = insertPdfTable(page, { rowCount: 1, columnCount: 1, styleId: 'univerBlueMediumStrongHeader' })
    expect(presetOnly.getTheme()).toEqual({ styleId: 'univerBlueMediumStrongHeader', options: { bandRow: true } })
    const custom = insertPdfTable(page, { rowCount: 1, columnCount: 1, snapshot: { id: 'author', name: 'Author', firstRow: { fill: '#123456' } },
      defaultCellStyle: { fontFamily: 'Courier', fontColor: '#369' } })
    expect(custom.getTheme()).toMatchObject({ styleId: 'author', options: { bandRow: true }, snapshot: { id: 'author' } })
    expect(custom.getData().body.defaultCellStyle).toMatchObject({ fontFamily: 'Courier', fontColor: [.2, .4, .6] })
    const legacy = insertPdfTable(page, { rowCount: 1, columnCount: 1, styleId: 'dark' })
    expect(legacy.getTheme()).toEqual({ styleId: 'dark', options: undefined })
    expect(() => insertPdfTable(page, { rowCount: 1, columnCount: 1, styleId: '' })).toThrow(/theme/)
  })
  test('point-positioned text boxes edit the same object and retain untouched style and history', () => {
    const { page, lock, updates } = fixture()
    const box = insertPdfTextBox(page, { id: 'label', text: '季度 A', left: 36, top: 24, width: 120, height: 48, fill: '#36f' })
    expect(box.getData().bounds).toEqual([36 / 600, 24 / 400, 156 / 600, 72 / 400])
    expect(getPdfTextBoxes(page).map(item => item.getId())).toEqual(['label'])
    box.setText('季度 B').setTextStyle({ bold: true }).setText('季度 B')
    expect(updates()).toBe(2)
    expect(box.getData()).toMatchObject({ text: '季度 B', bold: true, textColor: [.2, .4, 1] })
    box.setTextStyle({ italic: true, baseline: 'superscript', textBackgroundColor: '#ffff00' }, { start: 1, end: 2 })
    expect(box.getTextRuns()).toEqual([
      expect.objectContaining({ start: 0, end: 1, italic: false, bold: true }),
      expect.objectContaining({ start: 1, end: 2, italic: true, baseline: 'superscript', textBackgroundColor: [1, 1, 0] }),
      expect.objectContaining({ start: 2, end: 4, italic: false, bold: true }),
    ])
    lock()
    expect(() => box.setText('denied')).toThrow(/not accepted/)
    expect(box.getText()).toBe('季度 B')
  })

  test('text anchor is the 1.6.3 horizontal fallback stored as object alignment', () => {
    const { page, updates } = fixture()
    const box = insertPdfTextBox(page, { id: 'anchored', text: 'A', left: 10, top: 10, width: 80, textAnchor: PdfTextAnchor.MIDDLE })
    expect(box.getData().alignment).toBe('center')
    expect(box.getTextAnchor()).toBe(PdfTextAnchor.MIDDLE)
    box.setTextAnchor(PdfTextAnchor.END)
    expect(box.getData().alignment).toBe('right')
    expect(box.getTextAnchor()).toBe(PdfTextAnchor.END)
    box.setTextAnchor(PdfTextAnchor.START)
    expect(box.getData().alignment).toBe('left')
    expect(updates()).toBe(2)
    expect(() => box.setTextAnchor('top' as PdfTextAnchor)).toThrow(/Invalid PDF text anchor/)
    expect(box.getTextAnchor()).toBe(PdfTextAnchor.START)
  })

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

  test('paragraph boundary Facade returns a stable UTF-16 caret and uses one owning transaction', () => {
    const { page, lock, updates } = fixture()
    const paragraph = insertPdfParagraph(page, { text: 'A😀' })
    paragraph.appendBlock({ id: 'right', text: 'B' })
    const left = paragraph.getBlocks()[0]!.id, before = updates()
    expect(paragraph.deleteBlockBoundary('right', 'backward', 0)).toEqual({ id: left, offset: 3 })
    expect(paragraph.getBlocks()).toMatchObject([{ id: left, text: 'A😀B' }])
    expect(updates()).toBe(before + 1)
    expect(paragraph.deleteBlockBoundary(left, 'backward', 0)).toBeNull()
    expect(paragraph.deleteBlockBoundary(left, 'forward', 4)).toBeNull()
    expect(updates()).toBe(before + 1)
    paragraph.appendBlock({ id: 'styled', text: 'Styled', textStyle: { bold: true } })
    const accepted = updates()
    expect(paragraph.deleteBlockBoundary('styled', 'backward', 0)).toEqual({ id: left, offset: 4 })
    expect(paragraph.getBlocks()[0]).toMatchObject({ text: 'A😀BStyled', textRuns: [
      { start: 0, end: 4 }, { start: 4, end: 10, textStyle: { bold: true } },
    ] })
    expect(updates()).toBe(accepted + 1)
    paragraph.setBlockTextStyle(left, { bold: true })
    paragraph.appendBlock({ id: 'tail', text: 'Tail' })
    const saved = paragraph.getBlocks(), revision = updates()
    lock()
    expect(() => paragraph.deleteBlockBoundary(left, 'forward', 10)).toThrow(/not accepted/)
    expect(paragraph.getBlocks()).toEqual(saved)
    expect(updates()).toBe(revision)
  })

  test('list boundary Facade preserves numbering, subtree formatting and permissions during exit and joins', () => {
    const { page, lock, updates } = fixture()
    const list = insertPdfList(page, { text: 'Parent', kind: 'ordered', preset: 'orderedMultilevel' })
    list.appendItem({ id: 'child', text: 'Child', level: 1 }).appendItem({ id: 'deep', text: 'Deep', level: 2, textStyle: { italic: true } })
    list.setStartNumber(7)
    const original = list.getItems(), revision = updates()
    expect(list.deleteItemBoundary('child', 'backward', 0)).toEqual({ id: 'child', offset: 0 })
    expect(list.getItems().map(item => item.level)).toEqual([0, 0, 1])
    expect(list.deleteItemBoundary('child', 'backward', 0)).toEqual({ id: 'child', offset: 0 })
    expect(list.getItems()[1]?.paragraph).toBe(true)
    expect(list.deleteItemBoundary('child', 'backward', 0)).toEqual({ id: original[0]!.id, offset: 6 })
    expect(list.getData().body).toMatchObject({ startNumber: 7, items: [
      { id: original[0]!.id, text: 'ParentChild', level: 0 }, { id: 'deep', text: 'Deep', level: 0, textStyle: { italic: true } },
    ] })
    expect(updates()).toBe(revision + 3)
    const saved = list.getItems()
    lock()
    expect(() => list.deleteItemBoundary('deep', 'backward', 0)).toThrow(/not accepted/)
    expect(list.getItems()).toEqual(saved)
    expect(updates()).toBe(revision + 3)
  })

  test('public paragraph and list range formatting persist runs through owning commands and permission guards', () => {
    const { page, lock, updates } = fixture()
    const paragraph = insertPdfParagraph(page, { text: 'A😀BC' })
    const id = paragraph.getBlocks()[0]!.id
    paragraph.setBlockTextRuns(id, [{ start: 0, end: 3, textStyle: { bold: true } }, { start: 3, end: 5, textStyle: { italic: false } }])
    paragraph.setBlockTextRangeStyle(id, 3, 4, { underline: true }).setBlockTextStyle(id, { fontSize: 18 })
    paragraph.setBlockText(id, 'A😀BC!')
    expect(paragraph.getBlocks()[0]).toMatchObject({ text: 'A😀BC!', textRuns: [
      { start: 0, end: 3, textStyle: { bold: true, fontSize: 18 } },
      { start: 3, end: 4, textStyle: { italic: false, underline: true, fontSize: 18 } },
      { start: 4, end: 6, textStyle: { italic: false, fontSize: 18 } },
    ] })
    const list = insertPdfList(page, { text: 'XY', kind: 'ordered', preset: 'orderedDecimalDot' }), itemId = list.getItems()[0]!.id
    list.setItemTextRuns(itemId, [{ start: 0, end: 1, textStyle: { bold: false } }, { start: 1, end: 2 }])
    list.setItemTextRangeStyle(itemId, 1, 2, { italic: true }).setItemText(itemId, 'XYZ')
    expect(list.getItems()[0]).toMatchObject({ textRuns: [
      { start: 0, end: 1, textStyle: { bold: false } }, { start: 1, end: 3, textStyle: { italic: true } },
    ] })
    const revision = updates(), saved = paragraph.getBlocks(), savedItems = list.getItems()
    expect(() => paragraph.setBlockTextRangeStyle(id, 2, 3, { bold: true })).toThrow(/selection/)
    lock()
    expect(() => paragraph.setBlockTextRuns(id, undefined)).toThrow(/not accepted/)
    expect(() => list.setItemTextRangeStyle(itemId, 0, 1, { bold: true })).toThrow(/not accepted/)
    expect(updates()).toBe(revision)
    expect(paragraph.getBlocks()).toEqual(saved)
    expect(list.getItems()).toEqual(savedItems)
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
    expect(table.getData().body.rowSizes).toEqual([70, expect.closeTo(50, 10)])
    table.insertRow(0)
    expect(table.getData().body.rowSizes).toEqual([expect.closeTo(60, 10), 70, expect.closeTo(50, 10)])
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

  test('new table cells use Univer margins while existing omitted margins remain compatible', () => {
    const defaults = { top: 4.5, right: 4.5, bottom: 4.5, left: 4.5 }
    const { page } = fixture()
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 1 })
    expect(table.getCell(0, 0).getStyle().padding).toEqual(defaults)
    const original = table.getCell(0, 0)
    original.setStyle({ fill: '#123456', padding: { top: 1, right: 2, bottom: 3, left: 4 } })
    table.insertRow(1).insertColumn(1)
    expect(original.getStyle()).toMatchObject({ padding: { top: 1, right: 2, bottom: 3, left: 4 } })
    expect(table.getCell(0, 1).getStyle().padding).toEqual(defaults)
    expect(table.getCell(1, 0).getStyle().padding).toEqual(defaults)
    expect(table.getCell(1, 1).getStyle().padding).toEqual(defaults)
    const legacy = { ...newPdfTable(1, 1), cells: [{ id: 'old', text: 'Legacy' }] }
    expect(normalizePdfStructuredContent(legacy)).toMatchObject({ cells: [{ id: 'old', text: 'Legacy' }] })
    const normalized = normalizePdfStructuredContent(legacy)
    expect(normalized.kind === 'table' && normalized.cells[0]!.style).toBeUndefined()
  })

  test('cell style clearing exposes the theme through the same command and refuses locked edits', () => {
    const { page, lock, updates } = fixture()
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 1 })
    const cell = table.getCell(0, 0)
    table.setTheme({ styleId: 'dark', options: { firstRow: true } })
    cell.setStyle({ fill: '#102030', fontColor: '#abcdef', verticalAlign: 'middle' })
    cell.clearStyle()
    expect(cell.getStyle()).toEqual({})
    expect(table.getTheme()).toEqual({ styleId: 'dark', options: { firstRow: true } })
    expect(updates()).toBe(3)
    cell.setStyle({ verticalAlign: 'bottom' })
    lock()
    expect(() => cell.clearStyle()).toThrow(/not accepted/)
    expect(cell.getStyle().verticalAlign).toBe('bottom')
    expect(updates()).toBe(4)
  })

  test('local cell fonts preserve layout and explicit false overrides through editing, search, merge and clearing', () => {
    const { page, objects, lock, updates } = fixture()
    const table = insertPdfTable(page, { rowCount: 1, columnCount: 2, cellTexts: ['First', 'Second'] })
    const cell = table.getCell(0, 1), originalId = cell.getId()
    cell.setStyle({ fontColor: '#369', fill: '#fedcba', verticalAlign: 'bottom', padding: { top: 1, right: 2, bottom: 3, left: 4 } })
    const typography = { fontFamily: 'Courier', fontSize: 24, bold: false, italic: true, underline: true, strikeout: true }
    cell.setTextStyle(typography)
    expect(cell.getTextStyle()).toEqual(typography)
    expect(Object.isFrozen(cell.getTextStyle())).toBe(true)
    cell.setTextStyle({ italic: false })
    expect(cell.getTextStyle()).toEqual({ ...typography, italic: false })
    const replaced = applyPdfObjectReplacements(objects, new Map([['2', 'Edited']]))
    expect(replaced[0]?.body).toMatchObject({ cells: [{ text: 'First' }, {
      text: 'Edited', style: { ...typography, italic: false, verticalAlign: 'bottom' },
    }] })
    table.merge({ top: 0, left: 0, bottom: 0, right: 1 }).split(0, 0)
    expect(table.getCell(0, 1).getId()).toBe(originalId)
    expect(cell.getTextStyle()).toEqual({ ...typography, italic: false })
    cell.clearTextStyle()
    expect(JSON.stringify(cell.getTextStyle())).toBe('{}')
    expect(cell.getStyle()).toMatchObject({ fontColor: [.2, .4, .6], verticalAlign: 'bottom',
      padding: { top: 1, right: 2, bottom: 3, left: 4 } })
    cell.setTextStyle({ bold: false, fontSize: 18 })
    const before = updates()
    lock()
    expect(() => cell.clearTextStyle()).toThrow(/not accepted/)
    expect(() => cell.setTextStyle({ fontSize: 20 })).toThrow(/not accepted/)
    expect(cell.getTextStyle()).toMatchObject({ bold: false, fontSize: 18 })
    expect(updates()).toBe(before)
  })

  test('table theme switching and restoration retain merged cell styles and reject unauthorized changes', () => {
    const { page, lock, updates } = fixture()
    const table = insertPdfTable(page, { rowCount: 2, columnCount: 2, cellTexts: ['Heading', 'Hidden', 'Body', 'Local'] })
    const hidden = table.getCell(0, 1), local = table.getCell(1, 1)
    hidden.setStyle({ fontFamily: 'Courier', fontSize: 24, bold: false, fill: '#123456',
      borders: { right: { color: '#abcdef', width: 2 } } })
    local.setStyle({ fontColor: '#369', fill: '#fedcba', italic: false, underline: true, verticalAlign: 'bottom' })
    table.merge({ top: 0, left: 0, bottom: 0, right: 1 })
    const before = table.getData().body, revision = updates()
    const options = { firstRow: true, firstCol: false, lastRow: false, lastCol: true, bandRow: true, bandCol: false }
    for (const styleId of ['plain', 'light', 'medium', 'dark'] as const) {
      table.setTheme({ styleId, options })
      expect(table.getTheme()).toEqual({ styleId, options })
      expect(table.getData().body.cells).toEqual(before.cells)
      expect(table.getData().body.merges).toEqual(before.merges)
    }
    table.clearTheme()
    expect(updates()).toBe(revision + 5)
    expect(table.getTheme()).toEqual({})
    expect(table.getData().body).toEqual({ ...before, theme: undefined })
    table.clearTheme()
    expect(updates()).toBe(revision + 5)
    table.split(0, 0)
    expect(table.getCell(0, 1).getId()).toBe(hidden.getId())
    expect(table.getCell(0, 1).getStyle()).toEqual(before.cells[1]!.style)
    table.setTheme({ styleId: 'dark', options })
    const saved = table.getData().body, accepted = updates()
    lock()
    expect(() => table.clearTheme()).toThrow(/not accepted/)
    expect(() => table.setTheme({ styleId: 'light' })).toThrow(/not accepted/)
    expect(table.getData().body).toEqual(saved)
    expect(updates()).toBe(accepted)
  })

  test('cell font validation shares paragraph bounds and never publishes malformed typography', () => {
    const { page, updates } = fixture()
    const cell = insertPdfTable(page, { rowCount: 1, columnCount: 1 }).getCell(0, 0)
    for (const style of [
      { fontSize: 0 }, { fontSize: 289 }, { fontSize: Number.NaN }, { fontFamily: '' }, { fontFamily: ' ' },
      { fontFamily: '字'.repeat(342) }, { bold: 'true' }, { italic: 1 }, { underline: null }, { strikeout: [] },
    ]) expect(() => cell.setTextStyle(style as Parameters<typeof cell.setTextStyle>[0])).toThrow(/text style/)
    expect(updates()).toBe(0)
    expect(cell.getStyle()).toMatchObject({ padding: { top: 4.5, right: 4.5, bottom: 4.5, left: 4.5 } })
    cell.setTextStyle({ fontFamily: 'Courier', fontSize: 24, bold: true })
    cell.setTextStyle({ fontFamily: undefined, bold: undefined })
    expect(JSON.stringify(cell.getTextStyle())).toBe('{"fontSize":24}')
    expect(updates()).toBe(2)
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
    const reflected = { ...table, flipX: true, flipY: true }
    expect(tableCellAtPoint(reflected, { x: .52, y: .65 }, 500, 300, 90)).toEqual({ row: 0, column: 0 })
    expect(tableCellAtPoint(reflected, { x: .88, y: .65 }, 500, 300, 90)).toEqual({ row: 1, column: 0 })
    const turned = { ...reflected, angle: 37 }
    const frame = tableCellFrameCommands(turned, bounds, { row: 0, column: 1 }, 500, 300, 90, '#0af', 'transparent')[0]
    if (frame?.kind !== 'polygon') throw new Error('Expected an outline spanning the merged table cells')
    const middle = frame.points.reduce(({ x, y }, point) => ({ x: x + point.x / 2000, y: y + point.y / 1200 }), { x: 0, y: 0 })
    expect(tableCellAtPoint(turned, middle, 500, 300, 90)).toEqual({ row: 0, column: 0 })
  })
})
