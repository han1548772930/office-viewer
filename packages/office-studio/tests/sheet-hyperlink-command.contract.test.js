import assert from 'node:assert/strict'
import { resolve } from 'node:path'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'

let server
let apiModule

beforeAll(async () => {
  server = await createServer({
    configFile: resolve(process.cwd(), 'vite.config.ts'),
    root: process.cwd(),
    server: { middlewareMode: true, hmr: false, watch: null },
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
    const previous = studio.getSelection()
    workbook.setActiveSheet('source')
    workbook.navigateToSheetHyperlink(' #gid=target ')
    assert.deepEqual(studio.getSelection(), previous)
    workbook.getActiveSheet().getRange('B2:D4').merge()
    workbook.navigateToSheetHyperlink('#gid=target&range=C3')
    assert.deepEqual(studio.getSelection(), { unitId: workbook.getId(), sheetId: 'target',
      startRow: 1, startColumn: 1, endRow: 3, endColumn: 3 })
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

test('Facade uses the selected local definition for typed links and holds a stable ID across sheet changes', () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const book = api.createWorkbook({ id: 'scoped-link', sheets: [{ id: 'first', name: 'First' }, { id: 'second', name: 'Second' }],
      activeSheetId: 'first', metadata: { definedNames: [
        { name: 'Report', id: 'shared', refersTo: 'First!$A$1' },
        { name: 'Report', id: 'scoped', localSheetId: 0, refersTo: 'Second!$E$5' },
      ] } })
    const url = book.getUrlOfDefineName('report')
    assert.equal(url, '#rangeid=scoped&gid=first')
    assert.equal(book.parseSheetHyperlink('#Report').name, 'Second!$E$5')
    assert.equal(book.parseSheetHyperlink('#rangeid=shared').name, 'First!$A$1')
    book.navigateToSheetHyperlink(url)
    assert.equal(book.parseSheetHyperlink(url).name, 'Second!$E$5')
    assert.equal(book.getUrlOfDefineName('Report'), '#rangeid=shared')
  } finally { studio.dispose() }
})

test('one hyperlink UI command set resolves focus, honors cancellation and expires with the final view', async () => {
  const { bindSheetHyperlinkUiHost, captureSheetHyperlinkUiCommandTarget } = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-hyperlink-ui-commands.ts')
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  const workbook = api.createWorkbook({ sheets: [{ id: 'links', name: 'Links' }] })
  const unitId = workbook.getId(), calls = [], input = { unitId, sheetId: 'links', key: 'B2' }
  let focus, selected = 'A1'
  const bind = id => bindSheetHyperlinkUiHost(studio, unitId, {
    id, active: () => true, focused: () => focus === id, selectionKey: () => selected,
    run(command, request) { calls.push([id, command, request.key, request.offset]); return true },
  })
  const insert = 'sheet.operation.insert-hyperlink', open = 'sheet.operation.open-cell-hyperlink', copy = 'sheet.operation.copy-cell-hyperlink'
  const a = bind('a'), b = bind('b')
  try {
    assert.equal(studio.executeCommandSync(open, input), false)
    focus = 'a'
    assert.equal(studio.executeCommandSync(insert, undefined), true)
    assert.equal(await studio.executeCommand(copy, { ...input, hostId: 'b', offset: 3 }), true)
    assert.deepEqual(calls, [['a', insert, 'A1', undefined], ['b', copy, 'B2', 3]])
    const captured = captureSheetHyperlinkUiCommandTarget(studio, insert, { unitId })
    selected = 'C3'
    assert.throws(() => captured.assertCurrent(), /更改/)
    assert.equal(studio.executeCommandSync(open, { ...input, expectedUserId: 'other' }), false)
    assert.equal(studio.executeCommandSync(open, { ...input, expectedRevision: studio.getWorkbookRevision(unitId) + 1 }), false)
    assert.equal(studio.executeCommandSync(open, { ...input, expectedHistoryGeneration: studio.editor.history.captureSavepoint(unitId).generation + 1 }), false)
    const skip = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === open) event.cancel = true })
    assert.equal(studio.executeCommandSync(open, input), false)
    skip.dispose()
    const lock = studio.acquireCommandLock([open], { id: 'link-open', message: '禁止打开' }, { unitId })
    try { assert.throws(() => studio.executeCommandSync(open, input)) } finally { lock.dispose() }
    assert.equal(calls.length, 2)
    a.dispose()
    assert.equal(studio.executeCommandSync(open, { ...input, hostId: 'a' }), false)
    assert.equal(studio.executeCommandSync(open, input), true)
    assert.deepEqual(calls.at(-1), ['b', open, 'B2', undefined])
    b.dispose()
    assert.throws(() => studio.executeCommandSync(open, input), /Unknown command/)
  } finally { a.dispose(); b.dispose(); studio.dispose() }
})

test('secondary windows keep transient hyperlink handlers separate while inheriting plugin commands', async () => {
  const { bindSheetHyperlinkUiHost } = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-hyperlink-ui-commands.ts')
  const studio = new apiModule.OfficeStudio()
  const unitId = apiModule.FOffice.newAPI(studio).createWorkbook({ sheets: [{ id: 'links', name: 'Links' }] }).getId()
  const calls = [], link = 'sheet.operation.insert-hyperlink'
  const bind = (api, id, key) => bindSheetHyperlinkUiHost(api, unitId, {
    id, active: () => true, focused: () => true, selectionKey: () => key,
    run(command, request) { calls.push([id, command, request.key]); return true },
  })
  const main = bind(studio, 'main', 'A1')
  const plugin = studio.registerCommand('test.window.shared', () => 'shared')
  const window = studio.createWorkbenchContext(unitId, { workbookWindow: { activeSheetId: 'links' } })
  try {
    const child = bind(window, 'child', 'C5')
    assert.equal(window.executeCommandSync(link, { unitId }), true)
    assert.equal(window.executeCommandSync('test.window.shared'), 'shared')
    assert.throws(() => window.registerCommand('test.window.shared', () => false), /already registered/)
    child.dispose()
    assert.throws(() => window.executeCommandSync(link, { unitId }), /Unknown command/)
    window.dispose()
    assert.equal(studio.executeCommandSync(link, { unitId }), true)
    assert.deepEqual(calls, [['child', link, 'C5'], ['main', link, 'A1']])
  } finally { if (!window.isDisposed) window.dispose(); plugin.dispose(); main.dispose(); studio.dispose() }
})

test('rich preview removal changes one ID, with one undo and redo and a reopenable snapshot', async () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'links', name: 'Links' }] })
    const unitId = workbook.getId(), range = workbook.getActiveSheet().getRange('A1'), text = 'one; two'
    range.setValue(text)
    await range.setRichTextHyperLink({ start: 0, end: 3 }, 'https://example.test/report')
    await range.setRichTextHyperLink({ start: 5, end: 8 }, 'https://example.test/report')
    const before = range.getRichTextHyperLinks(), history = () => studio.editor.history.units[unitId].undo.length
    const count = history(), span = { start: 5, end: 8, linkId: before[1].id, expectedText: text }
    const remove = () => studio.executeCommandSync('sheet.command.remove-cell-hyperlink', { unitId, sheetId: 'links', row: 0, col: 0, span })
    remove()
    assert.equal(history(), count + 1)
    assert.deepEqual(range.getRichTextHyperLinks(), [before[0]])
    assert.equal(studio.getWorkbookModel(unitId).sheets[0].cells['0:0'].value, text)
    workbook.undo()
    assert.deepEqual(range.getRichTextHyperLinks(), before)
    workbook.redo()
    assert.deepEqual(range.getRichTextHyperLinks(), [before[0]])
    const reopened = api.createWorkbook({ ...studio.getWorkbookModel(unitId), id: 'preview-reopened' })
    assert.deepEqual(reopened.getActiveSheet().getRange('A1').getRichTextHyperLinks(), [before[0]])
  } finally { studio.dispose() }
})


test('name facade publishes each edit to one workbook history and enforces live handles', () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'source', name: 'Source' }] })
    const draft = workbook.newDefinedNameBuilder().setName('Budget').setRef('Source!$B$2').setComment('original').build()
    workbook.insertDefinedNameBuilder(draft)
    const live = workbook.getDefinedName('budget')
    assert.equal(live.getComment(), 'original')
    live.setName('Costs')
    assert.equal(workbook.getDefinedName('Budget'), null)
    workbook.undo()
    assert.equal(live.getName(), 'Budget')
    workbook.redo()
    assert.equal(live.getName(), 'Costs')
    assert.equal(workbook.deleteDefinedName('Costs'), true)
    assert.throws(() => live.getName())
    workbook.undo()
    assert.equal(live.getFormulaOrRefString(), 'Source!$B$2')
    assert.equal(workbook.getDefinedNames().length, 1)
  } finally { studio.dispose() }
})


import { sheetImageAt, sheetImageFixture } from './fixtures/sheet-image-fixture.js'

test('inaccessible local declaration shadows an otherwise readable workbook definition', () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const { workbook, sheet } = sheetImageFixture()
    workbook.metadata = { definedNames: [{ name: 'Budget', refersTo: '=A1' }, { name: 'Budget', localSheetId: sheet.id, refersTo: '=MissingSheet!B2' }] }
    const book = api.createWorkbook(workbook)
    assert.equal(book.getDefinedNames().length, 1)
    assert.equal(book.getDefinedName('Budget'), null)
    assert.equal(book.deleteDefinedName('Budget'), false)
  } finally { studio.dispose() }
})

test('floating image placement is atomic and preview requires an active editor owner', () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const { workbook, sheet, axes } = sheetImageFixture()
    sheet.images = ['a', 'b'].map(id => sheetImageAt(id, axes))
    const book = api.createWorkbook(workbook), owner = book.getActiveSheet()
    const history = () => studio.editor.history.units[book.getId()].undo.length
    const images = () => studio.getWorkbookModel(book.getId()).sheets[0].images
    const before = JSON.stringify(images()), count = history()
    assert.equal(owner.getImages()[0].previewOpacity(0.1), false)
    const placement = drawingId => ({ drawingId, placement: { kind: '2', bounds: { left: 150, top: 100, width: 90, height: 40 } } })
    for (const id of ['a', 'absent']) assert.throws(() => owner.setImagePlacements([placement('a'), placement(id)]))
    assert.equal(history(), count)
    assert.equal(JSON.stringify(images()), before)
    assert.equal(owner.setImagePlacements([placement('a'), placement('b')]), true)
    assert.equal(history(), count + 1)
    assert.deepEqual(images().map(image => image.anchorType), ['2', '2'])
    book.undo()
    assert.equal(JSON.stringify(images()), before)
    book.redo()
    assert.deepEqual(images().map(image => image.absolutePosition.left), [150, 150])
  } finally { studio.dispose() }
})


test('floating image flip and reset share the worksheet history and refuse partial writes', () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const { workbook, sheet, axes } = sheetImageFixture()
    sheet.images = ['a', 'b'].map(id => sheetImageAt(id, axes, undefined, { rotation: 35, crop: { top: 1, left: 2, bottom: 1, right: 0 } }))
    const book = api.createWorkbook(workbook), owner = book.getActiveSheet()
    const images = () => studio.getWorkbookModel(book.getId()).sheets[0].images
    const before = JSON.stringify(images())
    assert.throws(() => owner.flipImages(['a', 'missing'], true, false))
    assert.throws(() => owner.resetImageSizes(['b', 'b']))
    assert.equal(JSON.stringify(images()), before)
    assert.equal(owner.flipImages(['a', 'b'], true, true), true)
    assert.ok(images().every(image => image.flipX && image.flipY))
    const flipped = JSON.stringify(images())
    assert.equal(owner.resetImageSizes(['b']), true)
    const reset = images()[1]
    assert.equal(reset.rotation ?? 0, 0)
    assert.equal(reset.crop, undefined)
    assert.equal(reset.size.width, reset.resource.width)
    assert.equal(reset.size.height, reset.resource.height)
    assert.ok(reset.flipX && reset.flipY)
    book.undo()
    assert.equal(JSON.stringify(images()), flipped)
    book.undo()
    assert.equal(JSON.stringify(images()), before)
  } finally { studio.dispose() }
})

test('one protected destination blocks the entire image placement or flip transaction', () => {
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const { workbook, sheet, axes } = sheetImageFixture()
    sheet.images = [sheetImageAt('a', axes), sheetImageAt('b', axes, { left: 450, top: 350, width: 80, height: 40 })]
    sheet.rangeProtectionRules = [{ id: 'hidden', permissionId: 'hidden-permission', ownerUserId: 'other-user',
      ranges: [{ startRow: 10, startCol: 0, endRow: 79, endCol: 39 }], editState: 'onlyMe', viewState: 'noOneElseCanView', allowedUserIds: [] }]
    const book = api.createWorkbook(workbook), owner = book.getActiveSheet()
    const images = () => JSON.stringify(studio.getWorkbookModel(book.getId()).sheets[0].images)
    const prior = images(), count = studio.editor.history.units[book.getId()].undo.length
    assert.throws(() => owner.flipImages(['a', 'b'], true, false))
    assert.throws(() => owner.setImagePlacements([{ drawingId: 'a', placement: { kind: '2', bounds: { left: 100, top: 400, width: 80, height: 40 } } }]))
    assert.equal(images(), prior)
    assert.equal(studio.editor.history.units[book.getId()].undo.length, count)
  } finally { studio.dispose() }
})

test('crop reopen closes only the captured session and observes synchronous cancellation', async () => {
  const { bindSheetImageCropper } = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-image-croppers.ts')
  const { bindSheetImageSelection } = await server.ssrLoadModule('/packages/office-studio/src/api/sheet-image-selection.ts')
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const { workbook, sheet, axes } = sheetImageFixture()
    sheet.images = [sheetImageAt('a', axes)]
    const unitId = api.createWorkbook(workbook).getId(), sheetId = sheet.id, imageId = 'a'
    const open = 'sheet.operation.open-image-crop', close = 'sheet.operation.close-image-crop'
    const calls = [], make = () => ({ sheetId, imageId, owner: {} })
    let current = make(), mode = 'replace'
    bindSheetImageSelection(studio, unitId, () => ({ sheetId, imageIds: [imageId] }))
    bindSheetImageCropper(studio, unitId, (id, input) => {
      calls.push(id)
      if (id === close) { assert.equal(input.isAuto, true); current = undefined }
      else current = make()
      return { handled: true }
    }, () => current)
    studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== close) return
      if (mode === 'replace') current = make()
      if (mode === 'retarget') event.params.imageId = 'different'
      if (mode === 'alias') event.params.drawingId = 'different'
      if (mode === 'version') delete event.params.expectedHistoryGeneration
      if (mode === 'flag') event.params.isCancel = true
      if (mode === 'cancel') event.cancel = true
    })
    const reopen = () => studio.executeCommandSync(open, { unitId, sheetId, imageId })
    assert.equal(reopen(), false); assert.deepEqual(calls, [])
    const replacement = current
    for (const attempt of ['cancel', 'retarget', 'alias', 'version', 'flag']) {
      mode = attempt
      assert.equal(reopen(), false)
      assert.equal(current, replacement)
      assert.deepEqual(calls, [])
    }
    mode = 'normal'; assert.equal(reopen(), true); assert.deepEqual(calls, [close, open])
    assert.notEqual(current, replacement)
  } finally { studio.dispose() }
})

test('picture links retain independent identity across command dispatch, undo and removal', async () => {
  const { sheetCellBodyFixture } = await server.ssrLoadModule('/packages/office-studio/tests/fixtures/sheet-image-fixture.js')
  const studio = new apiModule.OfficeStudio({ bindServerIdentityOnFirstLogin: true }), api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'links', name: 'Links' }] })
    const unitId = workbook.getId(), range = workbook.getActiveSheet().getRange('A1')
    studio.commitWorkbook(unitId, 'mixed cell', model => { model.sheets[0].cells['0:0'] = sheetCellBodyFixture() })
    const [first, second] = range.getPictureHyperLinks()
    assert.equal(first.pictureId, 'first')
    assert.equal(second.expectedTarget, null)
    assert.equal(await range.setPictureHyperLink(second, first.expectedTarget), true)
    const after = range.getPictureHyperLinks()
    assert.equal(after[1].expectedTarget, first.expectedTarget)
    assert.deepEqual(after[0], first)
    assert.throws(() => range.cancelPictureHyperLink(second))
    assert.equal(range.cancelPictureHyperLink(after[1]), true)
    assert.equal(range.getPictureHyperLinks()[1].expectedTarget, null)
    assert.equal(range.getValue(), 'ABCD')
    await api.undo()
    assert.deepEqual(range.getPictureHyperLinks(), after)
    let received
    const owner = apiModule.bindSheetHyperlinkUiHost(studio, unitId, { id: 'pictures', active: () => true,
      focused: () => true, selectionKey: () => 'A1', run(_, input) { received = input; return true } })
    try {
      const command = 'sheet.operation.open-cell-hyperlink'
      assert.equal(studio.executeCommandSync(command, { unitId, pictureId: 'second' }), true)
      assert.equal(received.pictureId, 'second')
      assert.throws(() => studio.executeCommandSync(command, { unitId, pictureId: 'second', offset: 1 }))
      const area = workbook.getActiveSheet().getRange('A1:B2')
      studio.commitWorkbook(unitId, 'hide A1', model => {
        model.sheets[0].rangeProtectionRules = [{ id: 'hidden', permissionId: 'private', ownerUserId: studio.currentUserId,
          ranges: [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }], editState: 'onlyMe', viewState: 'noOneElseCanView', allowedUserIds: [] }]
      })
      assert.equal(studio.bindAuthenticatedServerIdentity('other-user'), true)
      received = undefined
      for (const read of [() => range.getPictureHyperLinks(), () => range.getCellData(), () => range.getBackground(),
        () => area.getValues(), () => area.getCellDatas(), () => area.getNumberFormats(),
        () => studio.executeCommandSync(command, { unitId, pictureId: 'second' })]) assert.throws(read, /查看权限/)
      assert.equal(received, undefined)
      assert.equal(workbook.getActiveSheet().getRange('B2').getValue(), null)
    } finally { owner.dispose() }
  } finally { studio.dispose() }
})


test('editing the winning picture link keeps lower layers and neighbouring text through undo and redo', async () => {
  const { sheetCellBodyFixture } = await server.ssrLoadModule('/packages/office-studio/tests/fixtures/sheet-image-fixture.js')
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'layers', name: 'Layers' }] })
    const unitId = workbook.getId(), range = workbook.getActiveSheet().getRange('A1')
    studio.commitWorkbook(unitId, 'overlapping links', model => {
      const cell = sheetCellBodyFixture()
      cell.metadata.publicBody.body.customRanges.push({ rangeType: 0, startIndex: 1, endIndex: 1, rangeId: 'link',
        properties: { url: 'https://example.test/upper', tooltip: 'picture', vendorUpper: 12 } })
      model.sheets[0].cells['0:0'] = cell
    })
    const [upper, neighbour] = range.getPictureHyperLinks()
    expectUpper(upper)
    function expectUpper(current) {
      assert.deepEqual(current, { pictureId: 'first', linkId: 'link', expectedTarget: 'https://example.test/upper' })
    }
    const original = range.getRichTextHyperLinks()
    assert.equal(await range.setPictureHyperLink(upper, 'https://example.test/changed'), true)
    const [changed] = range.getPictureHyperLinks()
    assert.notEqual(changed.linkId, upper.linkId)
    assert.equal(changed.expectedTarget, 'https://example.test/changed')
    assert.throws(() => range.cancelPictureHyperLink(upper))
    assert.equal(range.cancelPictureHyperLink(changed), true)
    const [lower, other] = range.getPictureHyperLinks()
    assert.equal(lower.expectedTarget, 'https://example.test/link')
    assert.deepEqual(other, neighbour)
    assert.deepEqual(range.getRichTextHyperLinks(), original)
    await api.undo()
    assert.deepEqual(range.getPictureHyperLinks()[0], changed)
    await api.undo()
    expectUpper(range.getPictureHyperLinks()[0])
    await api.redo(); await api.redo()
    assert.deepEqual(range.getPictureHyperLinks()[0], lower)
  } finally { studio.dispose() }
})


test('legacy picture selections enumerate visible slots only and keep the caption link across history', async () => {
  const { sheetCellBodyFixture } = await server.ssrLoadModule('/packages/office-studio/tests/fixtures/sheet-image-fixture.js')
  const studio = new apiModule.OfficeStudio(), api = apiModule.FOffice.newAPI(studio)
  try {
    const workbook = api.createWorkbook({ sheets: [{ id: 'legacy', name: 'Legacy' }] })
    const sheet = workbook.getActiveSheet(), range = sheet.getRange('A1'), target = 'https://example.test/legacy'
    studio.commitWorkbook(workbook.getId(), 'legacy image cells', model => {
      for (let row = 0; row < 3; row++) {
        const cell = sheetCellBodyFixture(row)
        cell.metadata = { hyperlinkTooltip: 'caption' }
        delete cell.richText
        cell.image.id = ['first', 'hidden', 'unlinked'][row]
        cell.hyperlink = row === 2 ? null : target
        if (row === 1) cell.image.metadata = { ...cell.image.metadata, publicDrawing: { visible: false } }
        model.sheets[0].cells[`${row}:0`] = cell
      }
    })
    const original = { pictureId: 'first', expectedTarget: target }
    assert.deepEqual(range.getPictureHyperLinks(), [original])
    assert.deepEqual(sheet.getRange('A2').getPictureHyperLinks(), [])
    assert.deepEqual(sheet.getRange('A3').getPictureHyperLinks(), [{ pictureId: 'unlinked', expectedTarget: null }])
    assert.equal(range.cancelPictureHyperLink(original), true)
    assert.deepEqual(range.getPictureHyperLinks(), [{ pictureId: 'first', expectedTarget: null }])
    assert.equal(range.getRichTextHyperLinks()[0].target, target)
    assert.equal(range.getRichTextHyperLinks()[0].tooltip, 'caption')
    assert.equal(range.getValue(), 'ABCD')
    await api.undo()
    assert.deepEqual(range.getPictureHyperLinks(), [original])
    assert.deepEqual(range.getRichTextHyperLinks(), [])
    await api.redo()
    assert.equal(range.getPictureHyperLinks()[0].expectedTarget, null)
    assert.equal(range.getRichTextHyperLinks()[0].target, target)
  } finally { studio.dispose() }
})
