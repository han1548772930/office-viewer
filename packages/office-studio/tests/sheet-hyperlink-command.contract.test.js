import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server
let apiModule

beforeAll(async () => {
  server = await createServer({
    configFile: resolve(process.cwd(), 'packages/office-studio/vite.config.ts'),
    root: process.cwd(),
    server: { middlewareMode: true, hmr: false },
    appType: 'custom',
    logLevel: 'error',
  })
  apiModule = await server.ssrLoadModule('/packages/office-studio/src/index.ts')
})

afterAll(async () => { await server?.close() })

test('cell hyperlink commands share model history, reject formulas, and retain links on reopen', () => {
  const studio = new apiModule.OfficeStudio()
  const api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'links', name: 'Links' }] })
    const params = { unitId: workbook.getId(), sheetId: 'links', row: 0, col: 0 }
    studio.executeCommandSync('sheet.command.set-cell-hyperlink', {
      ...params, draft: { target: 'https://example.com/report', display: 'Report' },
    })
    const cell = () => studio.getWorkbookModel(workbook.getId()).sheets[0].cells['0:0']
    assert.equal(cell().hyperlink, 'https://example.com/report')
    assert.equal(cell().value, 'Report')
    workbook.undo()
    assert.equal(cell(), undefined)
    workbook.redo()
    assert.equal(cell().hyperlink, 'https://example.com/report')

    const snapshot = studio.getWorkbookModel(workbook.getId())
    const reopened = api.createWorkbook({ ...snapshot, id: 'links-reopened' })
    assert.equal(studio.getWorkbookModel(reopened.getId()).sheets[0].cells['0:0'].hyperlink, 'https://example.com/report')
    studio.executeCommandSync('sheet.command.remove-cell-hyperlink', params)
    assert.equal(cell().hyperlink, null)
    assert.equal(cell().value, 'Report')
    workbook.undo()
    assert.equal(cell().hyperlink, 'https://example.com/report')

    studio.executeCommandSync('sheet.command.set-range-values', {
      unitId: workbook.getId(), sheetId: 'links',
      range: { startRow: 1, endRow: 1, startColumn: 0, endColumn: 0 }, values: [['=SUM(1,2)']],
    })
    assert.throws(() => studio.executeCommandSync('sheet.command.set-cell-hyperlink', {
      ...params, row: 1, draft: { target: 'https://example.com', display: 'Blocked' },
    }), /公式/)
    assert.equal(studio.getWorkbookModel(workbook.getId()).sheets[0].cells['1:0'].formula, '=SUM(1,2)')
  } finally {
    studio.dispose()
  }
})

test('hyperlink label types share command history and survive reopening after replacement and removal', () => {
  const studio = new apiModule.OfficeStudio()
  const api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'typed-links', name: 'Typed links' }] })
    const params = { unitId: workbook.getId(), sheetId: 'typed-links', col: 0 }
    studio.executeCommandSync('sheet.command.set-range-values', {
      ...params, range: { startRow: 0, endRow: 2, startColumn: 0, endColumn: 0 }, values: [[42.5], [false], [7]],
    })
    const cell = row => studio.getWorkbookModel(workbook.getId()).sheets[0].cells[`${row}:0`]
    const samples = [
      { display: '', expected: '42.5' },
      { display: '', expected: 'FALSE' },
      { display: '=SUM(1,2)', expected: '=SUM(1,2)' },
    ]
    for (const [row, sample] of samples.entries()) {
      const original = structuredClone(cell(row))
      studio.executeCommandSync('sheet.command.set-cell-hyperlink', {
        ...params, row, draft: { target: 'https://example.com/report', display: sample.display },
      })
      assert.equal(cell(row).value, sample.expected)
      assert.equal(cell(row).dataType, 'text')
      assert.equal(cell(row).cachedDataType, null)
      assert.equal(cell(row).formula, null)
      workbook.undo()
      assert.deepEqual(cell(row), original)
      workbook.redo()
      assert.equal(cell(row).dataType, 'text')
      studio.executeCommandSync('sheet.command.remove-cell-hyperlink', { ...params, row })
      assert.equal(cell(row).hyperlink, null)
      assert.equal(cell(row).value, sample.expected)
      assert.equal(cell(row).dataType, 'text')
      workbook.undo()
      assert.equal(cell(row).hyperlink, 'https://example.com/report')
    }

    const snapshot = studio.getWorkbookModel(workbook.getId())
    const reopened = api.createWorkbook({ ...snapshot, id: 'typed-links-reopened' })
    for (const [row, sample] of samples.entries()) {
      const restored = studio.getWorkbookModel(reopened.getId()).sheets[0].cells[`${row}:0`]
      assert.equal(restored.value, sample.expected)
      assert.equal(restored.dataType, 'text')
      assert.equal(restored.cachedDataType, null)
      assert.equal(restored.formula, null)
      assert.equal(restored.hyperlink, 'https://example.com/report')
    }
  } finally {
    studio.dispose()
  }
})

test('workbook hyperlink navigation activates the target sheet and selects the linked range', () => {
  const studio = new apiModule.OfficeStudio()
  const api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [
      { id: 'source', name: 'Source' },
      { id: 'target', name: 'Quarter Report' },
    ] })
    workbook.navigateToSheetHyperlink('#gid=target&range=B2%3AC4')
    assert.equal(workbook.getActiveSheet()?.getSheetId(), 'target')
    assert.deepEqual(studio.getSelection(), {
      startRow: 1, startColumn: 1, endRow: 3, endColumn: 2,
      sheetId: 'target', unitId: workbook.getId(),
    })
    assert.throws(() => workbook.navigateToSheetHyperlink('#gid=missing&range=A1'), /Invalid internal worksheet hyperlink/)
    assert.throws(() => workbook.navigateToSheetHyperlink('https://example.com'), /Invalid internal worksheet hyperlink/)
  } finally {
    studio.dispose()
  }
})

test('range hyperlink Facade applies address targets, independent span edits and one undoable bulk removal', async () => {
  const studio = new apiModule.OfficeStudio()
  const api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'links', name: 'Links' }] })
    const sheet = workbook.getActiveSheet(), first = sheet.getRange('A1'), second = sheet.getRange('A2')
    first.setValue('one; two')
    await first.setRichTextHyperLink({ start: 0, end: 3 }, second.getUrl(), undefined, 'jump')
    await first.setRichTextHyperLink({ start: 5, end: 8 }, 'https://example.test/two')
    await second.setHyperLink('https://example.test/full', 'Full')
    const original = first.getRichTextHyperLinks()
    assert.deepEqual(original.map(link => link.display), ['one', 'two'])
    assert.equal(first.getHyperLinks()[0].url, '#gid=links&range=A2')
    await first.updateHyperLink('https://example.test/one', 'One updated')
    assert.equal(first.getRichTextHyperLinks()[0].tooltip, 'jump')
    assert.equal(first.getRichTextHyperLinks()[0].id, original[0].id)
    assert.equal(first.getRichTextHyperLinks()[1].id, original[1].id)
    workbook.undo()
    assert.deepEqual(first.getRichTextHyperLinks(), original)
    assert.equal(sheet.getRange('A1:A2').cancelHyperLink(), true)
    assert.deepEqual(first.getRichTextHyperLinks(), [original[1]])
    assert.deepEqual(second.getHyperLinks(), [])
    workbook.undo()
    assert.deepEqual(first.getRichTextHyperLinks(), original)
    assert.equal(second.getHyperLinks()[0].label, 'Full')
    const reopened = api.createWorkbook({ ...structuredClone(studio.getWorkbookModel(workbook.getId())), id: 'rich-links-reopen' })
    assert.deepEqual(reopened.getActiveSheet().getRange('A1').getRichTextHyperLinks(), original)
  } finally { studio.dispose() }
})

test('defined-name Facade and cross-unit navigation use live targets and target range permissions', async () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const source = api.createWorkbook({ id: 'source-links', sheets: [{ id: 'source', name: 'Source' }] })
    const target = api.createWorkbook({ id: 'destination-links', sheets: [{ id: 'destination', name: 'Results' }],
      metadata: { definedNames: [{ id: 'report-id', name: 'Report', refersTo: 'Results!$C$4:$E$8' }] } })
    const nameUrl = target.getUrlOfDefineName('Report')
    assert.equal(nameUrl, '#rangeid=report-id')
    const link = `${nameUrl}&unitid=${target.getId()}`
    await source.getActiveSheet().getRange('A1').setHyperLink(link, 'Open report')
    assert.equal(source.parseSheetHyperlink(link).type, 'rangeid')
    assert.equal(source.parseSheetHyperlink('#gid=missing').type, 'invalid')
    source.navigateToSheetHyperlink(link)
    assert.equal(studio.activeWorkbookId, target.getId())
    assert.deepEqual(studio.getSelection(), { unitId: target.getId(), sheetId: 'destination',
      startRow: 3, endRow: 7, startColumn: 2, endColumn: 4 })
    assert.throws(() => target.getUrlOfDefineName('missing'), /Defined name/)
  } finally { studio.dispose() }
})
