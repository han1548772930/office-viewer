import { connectionFixtureIds, slicerConnectionsWorkbook } from './fixtures/slicer-connections-fixture.js'
import { OfficeComputeClient } from '../src/compute/client.ts'
import { nodeComputeWorkerOptions } from './fixtures/node-compute-worker.js'
import { setSheetCellStyleProperties } from '../src/features/sheet-workbench/sheet-style-inheritance.ts'
import assert from 'node:assert/strict'
import { afterEach, test, vi } from 'vitest'
vi.mock('../src/features/sheet-images/sheet-image-io.ts', () => ({ readSheetImageResources: vi.fn(async resources => resources), decodeSheetImageSource: vi.fn(async () => ({ naturalWidth: 10, naturalHeight: 10, src: 'decoded' })) }))
import { restoreLegacySheetPrintFit } from '../src/parser/workbookPrintSettings.ts'
import { prepareSheetPrint } from '../src/features/sheet-print/sheet-print-preparation.ts'
import { readSheetImageResources, decodeSheetImageSource } from '../src/features/sheet-images/sheet-image-io.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { createSheetPrintSettings } from '../src/features/sheet-print/sheet-print-model.ts'
import { defaultCellStyle } from '../src/domain/model.ts'
import { createSheetPrintPageScene } from '../src/features/sheet-print/sheet-print-scene.ts'
import { sheetCellBodyFixture, sheetImageAt, sheetImageFixture } from './fixtures/sheet-image-fixture.js'
import { nativeHeaderSample } from './fixtures/sheet-print-native-header.js'
afterEach(() => { vi.unstubAllGlobals(); vi.clearAllMocks() })
function sample() {
  const workbook = createBlankWorkbook(); workbook.id = 'prepare'; const sheet = workbook.sheets[0]; sheet.id = workbook.activeSheetId = 's'; sheet.defaultRowHeight = 20; sheet.defaultColumnWidth = 40; sheet.rowCount = 20; sheet.columnCount = 20
  sheet.cells['0:0'] = createCell(0, 0, 'Data'); const settings = createSheetPrintSettings(); settings.layout.freeze = []
  const load = vi.fn(async () => []); vi.stubGlobal('document', { fonts: { ready: Promise.resolve(), load }, createElement: tag => { assert.equal(tag, 'canvas'); return { getContext: () => null } } })
  return { workbook, sheet, settings, load }
}
test('native header preparation owns shared media, fonts and disposal across page scenes', async () => {
  const { load } = sample(), { workbook, header, settings } = nativeHeaderSample()
  header.differentFirst = false; header.differentOddEven = false
  const output = await prepareSheetPrint(workbook, settings)
  assert.equal(readSheetImageResources.mock.calls.length, 1)
  assert.ok(load.mock.calls.some(([font]) => font.includes('16px') && font.includes('Arial')))
  const resource = output.nativeHeaders.get('s').images.get('LH'), decoded = output.imageSource(resource)
  const product = createSheetPrintPageScene(output, output.plan.pages[0])
  assert.ok(product.scene.commands.some(command => command.kind === 'image' && command.source === decoded))
  product.dispose(); output.dispose(); assert.equal(decoded.src, ''); assert.equal(output.nativeHeaders.size, 0)
})
test('native header preparation abort releases late decoded media and preserves native source', async () => {
  sample(); const { workbook, settings, native } = nativeHeaderSample(), controller = new AbortController(), before = JSON.stringify(native)
  let finish
  decodeSheetImageSource.mockImplementationOnce(() => new Promise(resolve => { finish = resolve }))
  const task = prepareSheetPrint(workbook, settings, { signal: controller.signal })
  while (!finish) await new Promise(resolve => setTimeout(resolve, 0))
  controller.abort(); await assert.rejects(task, /取消/)
  const decoded = { naturalWidth: 1, naturalHeight: 1, src: 'late-image' }; finish(decoded)
  await new Promise(resolve => setTimeout(resolve, 0)); assert.equal(decoded.src, '')
  assert.equal(JSON.stringify(native), before)
})
test('exact resolved targets are authorized before media work and reauthorized on publication', async () => {
  const { workbook, settings } = sample(), check = vi.fn(), output = await prepareSheetPrint(workbook, settings, { assertPrintTargets: check })
  assert.equal(check.mock.calls.length, 2); assert.ok(check.mock.calls[0][0].every(target => target.sheetId === 's')); output.dispose(); output.dispose()
})
test('native unresolved print semantics refuse fallback until explicitly replaced', async () => {
  const { workbook, sheet, settings } = sample(); sheet.metadata = { printOfficeSource: { version: 1, baseline: { layout: { ...settings.layout }, render: { ...settings.render } }, unresolved: ['SHEET_PRINT_NATIVE_DYNAMIC_AREA'] } }
  await assert.rejects(prepareSheetPrint(workbook, settings), /SHEET_PRINT_NATIVE_UNRESOLVED/)
  settings.sheets = { s: { printAreas: [{ startRow: 0, endRow: 2, startCol: 0, endCol: 2 }] } }; const output = await prepareSheetPrint(workbook, settings); output.dispose()
})
test('explicit selection and one-job overrides bypass only the unapplied native area diagnostic', async () => {
  const { workbook, sheet, settings } = sample()
  const source = { version: 1, baseline: {}, unresolved: ['SHEET_PRINT_NATIVE_DYNAMIC_AREA'], native: { definedNames: { '_xlnm.Print_Area': 'Data!#REF!' } } }
  sheet.metadata = { printOfficeSource: source }
  const range = { startRow: 0, endRow: 0, startCol: 0, endCol: 0 }
  const selections = [{ sheetId: 's', ranges: [range] }], check = vi.fn()
  settings.layout.area = 'CurrentSelection'
  const selection = await prepareSheetPrint(workbook, settings, { selections, assertPrintTargets: check })
  assert.deepEqual(check.mock.calls, [[[ { sheetId: 's', range } ]], [[ { sheetId: 's', range } ]]])
  selection.dispose()
  settings.layout.area = 'Workbook'; settings.layout.subUnitIds = [{ id: 's', range }, 's']
  await assert.rejects(prepareSheetPrint(workbook, settings), /SHEET_PRINT_NATIVE_DYNAMIC_AREA/)
  const ignored = await prepareSheetPrint(workbook, settings, { ignorePrintArea: true })
  ignored.dispose()
  assert.equal(source.native.definedNames['_xlnm.Print_Area'], 'Data!#REF!')
  source.unresolved.push('SHEET_PRINT_NATIVE_COMMENTS_ERRORS')
  await assert.rejects(prepareSheetPrint(workbook, settings, { ignorePrintArea: true }), /SHEET_PRINT_NATIVE_COMMENTS_ERRORS/)
})
test('a merged cell image prepares its owner even when the requested range starts inside the merge', async () => {
  const { workbook, sheet, settings } = sample(), resource = { id: 'merged', source: 'data:image/png;base64,UE5H', mimeType: 'image/png', width: 10, height: 10 }
  sheet.mergedRanges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]; sheet.cells['0:0'].image = { resource }
  settings.layout.area = 'CurrentSelection'; const output = await prepareSheetPrint(workbook, settings, { selections: [{ sheetId: 's', ranges: [{ startRow: 0, endRow: 0, startCol: 1, endCol: 1 }] }] })
  assert.equal(readSheetImageResources.mock.calls.length, 1); const source = output.imageSource(resource); assert.equal(source.src, 'decoded'); output.dispose(); assert.equal(source.src, '')
})
test('out-of-range unsupported shapes cannot block a safe selected print area', async () => {
  const { workbook, sheet, settings } = sample(); sheet.shapes = [{ id: 'offpage', sheetId: 's', geometry: { width: 20, height: 20, matrix: { a: 1, b: 0, c: 0, d: 1, e: 400, f: 400 } }, source: { kind: 'preset', preset: 'unmapped' } }]
  settings.layout.area = 'CurrentSelection'; const output = await prepareSheetPrint(workbook, settings, { selections: [{ sheetId: 's', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }] }); output.dispose()
})
test('decoded media memory is preflighted before an oversized image decode', async () => {
  const { workbook, sheet, settings } = sample(); sheet.cells['0:0'].image = { resource: { id: 'large', source: 'data:image/png;base64,UE5H', mimeType: 'image/png', width: 10000, height: 10000 } }
  await assert.rejects(prepareSheetPrint(workbook, settings, { maxWorkingBytes: 1024 * 1024 }), /SHEET_PRINT_LIMIT/); assert.equal(decodeSheetImageSource.mock.calls.length, 0)
})
test('font cancellation settles even if the browser font promise never resolves', async () => {
  const { workbook, settings, load } = sample(), controller = new AbortController(); load.mockImplementation(() => new Promise(() => {}))
  const output = prepareSheetPrint(workbook, settings, { signal: controller.signal }); while (!load.mock.calls.length) await new Promise(resolve => setTimeout(resolve, 0))
  controller.abort(); await assert.rejects(output, /取消/)
})
test('rich text fonts are prepared alongside the cell base font', async () => {
  const { workbook, sheet, settings, load } = sample(); setSheetCellStyleProperties(sheet.cells['0:0'], defaultCellStyle()); sheet.cells['0:0'].richText = [{ text: 'Data', fontFamily: 'Print Font', fontSize: 20, bold: true }]
  const output = await prepareSheetPrint(workbook, settings); assert.ok(load.mock.calls.some(([font]) => font.includes('Print Font') && font.includes(String(20 * 4 / 3)))); output.dispose()
})

test('print preparation shares full-range conditional statistics with all page fragments', async t => {
  const workerOptions = await nodeComputeWorkerOptions()
  const { workbook, sheet, settings } = sample()
  sheet.cells['0:0'] = createCell(0, 0, 2)
  sheet.cells['1:0'] = createCell(1, 0, 8)
  sheet.cells['10:0'] = createCell(10, 0, 2)
  sheet.conditionalFormats = [{ id: 'mean', type: 'average', priority: 1, formula1: '', operator: 'greaterThan',
    ranges: [{ startRow: 0, endRow: 10, startCol: 0, endCol: 0 }], style: { fill: '#b73ce1' } }]
  settings.layout.area = 'CurrentSelection'
  const output = await prepareSheetPrint(workbook, settings, {
    selections: [{ sheetId: 's', ranges: [{ startRow: 0, endRow: 1, startCol: 0, endCol: 0 }] }],
    computeClientFactory: options => new OfficeComputeClient({ ...workerOptions, ...options }),
  })
  t.onTestFinished(() => output.dispose())
  const prepared = output.conditionalStatistics.get('s'), target = output.plan.sheets.get('s').sheet
  assert.equal(prepared.read(target.conditionalFormats[0]).average, 4, 'off-page values contribute to range statistics')
  Object.defineProperty(target.cells, 'A11', { enumerable: true, get() { throw new Error('page rescanned conditional source') } })
  const page = createSheetPrintPageScene(output, output.plan.pages[0])
  assert.ok(page.scene.commands.some(command => command.kind === 'rect' && command.fill === '#b73ce1'))
  page.dispose(); output.dispose()
  assert.equal(output.conditionalStatistics.size, 0)
})

const setupXml = attrs => `<pageSetup xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ${attrs}/>`
function addErrorSource(sheet, xml) {
  sheet.metadata = { ...sheet.metadata, printOfficeSource: { unresolved: ['SHEET_PRINT_NATIVE_COMMENTS_ERRORS'],
    native: { version: 1, nodes: { pageSetup: xml }, definedNames: {} } } }
}
for (const [mode, replacement] of [['blank', ''], ['dash', '--'], ['NA', '#N/A']]) {
  test(`native errors=${mode} changes only typed errors at page paint time`, async () => {
    const { workbook, sheet, settings } = sample()
    sheet.defaultColumnWidth = 160
    sheet.cells['0:0'] = { ...createCell(0, 0, '#REF!'), dataType: 'error' }
    sheet.cells['1:0'] = { ...createCell(1, 0, '#DIV/0!'), formula: '=1/0', dataType: 'formula', cachedDataType: 'error' }
    sheet.cells['2:0'] = { ...createCell(2, 0, '#REF!'), dataType: 'text' }
    addErrorSource(sheet, setupXml(`errors="${mode}"`))
    const before = structuredClone(sheet), prepared = await prepareSheetPrint(workbook, settings)
    try {
      const page = createSheetPrintPageScene(prepared, prepared.plan.pages[0])
      try {
        const labels = page.scene.commands.filter(command => command.kind === 'text').map(command => command.text)
        assert.equal(labels.filter(label => label === '#REF!').length, 1)
        assert.ok(!labels.includes('#DIV/0!'))
        assert.equal(labels.filter(label => label === replacement).length, replacement ? 2 : 0)
        assert.deepEqual(sheet, before)
      } finally { page.dispose() }
    } finally { prepared.dispose() }
  })
}
test('native print comments or unrecognized error modes keep the unresolved guard', async () => {
  for (const xml of [setupXml('errors="blank" cellComments="atEnd"'), setupXml('cellComments="asDisplayed" errors="NA"'),
    setupXml('errors="unknown"'), '<pageSetup errors="dash"/>', '<!DOCTYPE x>' + setupXml('errors="blank"')]) {
    const { workbook, sheet, settings } = sample(); addErrorSource(sheet, xml)
    await assert.rejects(prepareSheetPrint(workbook, settings), /SHEET_PRINT_NATIVE_COMMENTS_ERRORS/)
  }
})

test('legacy mode is editable and does not override an explicit return to displayed', async () => {
  const { workbook, sheet, settings } = sample()
  addErrorSource(sheet, setupXml('errors="blank"'))
  settings.sheets = { s: { firstPageNumber: 3 } }
  const recovered = restoreLegacySheetPrintFit(settings, workbook.sheets)
  assert.equal(recovered.sheets.s.firstPageNumber, 3)
  assert.equal(recovered.sheets.s.printErrors, 'blank')
  recovered.sheets.s.printErrors = 'displayed'
  const reopened = restoreLegacySheetPrintFit(recovered, workbook.sheets)
  assert.equal(reopened.sheets.s.printErrors, 'displayed')
  const prepared = await prepareSheetPrint(workbook, reopened)
  try { assert.equal(prepared.nativeErrorText.has('s'), false) } finally { prepared.dispose() }
})
test('authored error display works without retained XML and cannot suppress notes diagnostics', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.defaultColumnWidth = 160
  sheet.cells['0:0'] = { ...createCell(0, 0, '#REF!'), dataType: 'error' }
  settings.sheets = { s: { printErrors: 'NA' } }
  const prepared = await prepareSheetPrint(workbook, settings)
  try {
    const page = createSheetPrintPageScene(prepared, prepared.plan.pages[0])
    try { assert.ok(page.scene.commands.some(command => command.kind === 'text' && command.text === '#N/A')) }
    finally { page.dispose() }
  } finally { prepared.dispose() }
  assert.equal(prepared.nativeErrorText.size, 0)
  addErrorSource(sheet, setupXml('cellComments="asDisplayed" errors="dash"'))
  await assert.rejects(prepareSheetPrint(workbook, settings), /SHEET_PRINT_NATIVE_COMMENTS_ERRORS/)
})

test('legacy device options restore independently and an explicit false takes precedence on subsequent openings', async () => {
  const { workbook, sheet, settings } = sample()
  addErrorSource(sheet, setupXml('blackAndWhite="true" draft="1" errors="dash"'))
  sheet.metadata.printOfficeSource.unresolved.push('SHEET_PRINT_NATIVE_BLACKANDWHITE', 'SHEET_PRINT_NATIVE_DRAFT')
  const recovered = restoreLegacySheetPrintFit(settings, workbook.sheets)
  assert.deepEqual(recovered.sheets.s, { blackAndWhite: true, draft: true, printErrors: 'dash' })
  const both = await prepareSheetPrint(workbook, recovered)
  try { assert.deepEqual(both.printMode('s'), { blackAndWhite: true, draft: true }) } finally { both.dispose() }
  recovered.sheets.s.blackAndWhite = false
  const onlyDraft = await prepareSheetPrint(workbook, recovered)
  try { assert.deepEqual(onlyDraft.printMode('s'), { blackAndWhite: false, draft: true }) } finally { onlyDraft.dispose() }
  recovered.sheets.s.draft = false
  const reopened = restoreLegacySheetPrintFit(recovered, workbook.sheets)
  const ready = await prepareSheetPrint(workbook, reopened)
  try { assert.equal(ready.nativeErrorText.get('s'), '--') } finally { ready.dispose() }
})

test('a diagnostic without a recoverable value still blocks printing', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.metadata = { printOfficeSource: { unresolved: ['SHEET_PRINT_NATIVE_DRAFT'] } }
  await assert.rejects(prepareSheetPrint(workbook, settings), /SHEET_PRINT_NATIVE_DRAFT/)
})

test('draft skips native logos and image decoding but retains body and header text', async () => {
  sample()
  const { workbook, settings, header, sheet } = nativeHeaderSample()
  header.differentFirst = false; header.differentOddEven = false
  sheet.cells['1:0'] = sheetCellBodyFixture(1, 0)
  settings.sheets = { s: { draft: true, blackAndWhite: true } }
  settings.render.gridlines = true
  const output = await prepareSheetPrint(workbook, settings)
  try {
    assert.equal(readSheetImageResources.mock.calls.length, 0)
    assert.equal(output.plan.sheets.get('s').sheet.showGridlines, false)
    const page = createSheetPrintPageScene(output, output.plan.pages[0])
    try {
      const text = page.scene.commands.filter(c => c.kind === 'text')
      assert.ok(text.some(c => c.text === 'Center'))
      assert.ok(text.some(c => c.text === 'Body' && c.color === '#000000'))
      assert.equal(page.scene.commands.some(c => c.kind === 'image'), false)
    } finally { page.dispose() }
    assert.equal(settings.render.gridlines, true)
  } finally { output.dispose() }
})

test('a remote drawing does not enlarge the draft print range or access an unrelated drawing source', async () => {
  sample()
  const { workbook, sheet, axes } = sheetImageFixture(), settings = createSheetPrintSettings()
  sheet.cells['0:0'] = createCell(0, 0, 'Body')
  sheet.images = [sheetImageAt('far', axes, { left: 2400, top: 1200, width: 120, height: 60 })]
  settings.sheets = { source: { draft: true } }
  const print = await prepareSheetPrint(workbook, settings)
  try {
    assert.equal(print.plan.pages.length, 1)
    assert.equal(print.plan.targets[0].range.endCol, 0)
    assert.equal(readSheetImageResources.mock.calls.length, 0)
    assert.equal(sheet.images[0].id, 'far')
  } finally { print.dispose() }
})

test('explicitly disabling legacy notes preserves the native error substitution while unknown values remain blocked', async () => {
  for (const position of ['asDisplayed', 'atEnd']) {
    const { workbook, sheet, settings } = sample()
    addErrorSource(sheet, setupXml(`cellComments="${position}" errors="dash"`))
    const migrated = restoreLegacySheetPrintFit(settings, workbook.sheets)
    assert.equal(migrated.sheets.s.cellComments, position)
    assert.equal(migrated.sheets.s.printErrors, 'dash')
    const empty = await prepareSheetPrint(workbook, migrated)
    try { assert.equal(empty.plan.pages.length, 1) } finally { empty.dispose() }
    migrated.sheets.s.cellComments = 'none'
    const recovered = restoreLegacySheetPrintFit(migrated, workbook.sheets)
    assert.equal(recovered.sheets.s.cellComments, 'none')
    const prepared = await prepareSheetPrint(workbook, recovered)
    try { assert.equal(prepared.nativeErrorText.get('s'), '--') } finally { prepared.dispose() }
    addErrorSource(sheet, setupXml(`cellComments="${position}" errors="unknown"`))
    await assert.rejects(prepareSheetPrint(workbook, recovered), /SHEET_PRINT_NATIVE_COMMENTS_ERRORS/)
  }
})

function commentLabels(prepared, page) {
  const output = createSheetPrintPageScene(prepared, page)
  try { return output.scene.commands.filter(item => item.kind === 'text').map(item => item.text) }
  finally { output.dispose() }
}
test('as displayed prints pinned notes in scope and rechecks permission before painting', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.cellNotes = [{ row: 0, col: 0, author: 'user', visible: true, text: 'pinned' },
    { row: 1, col: 0, author: 'user', visible: false, text: 'hidden' },
    { row: 2, col: 0, author: 'user', visible: true, text: 'outside' }]
  settings.sheets = { s: { cellComments: 'asDisplayed', printAreas: [{ startRow: 0, endRow: 1, startCol: 0, endCol: 0 }] } }
  let allowed = true
  const prepared = await prepareSheetPrint(workbook, settings, { assertPrintTargets() { if (!allowed) throw new Error('revoked') } })
  try {
    const page = prepared.plan.pages[0], labels = commentLabels(prepared, page)
    assert.ok(labels.includes('pinned')); assert.ok(!labels.includes('hidden') && !labels.includes('outside'))
    allowed = false
    assert.throws(() => commentLabels(prepared, page), /revoked/)
  } finally { prepared.dispose() }
})
test('at end paginates long notes and thread replies once per sheet with repeated titles and a bounded page count', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.cellNotes = [{ row: 0, col: 0, author: 'user', visible: false, text: 'one note\n' + 'long\n'.repeat(180) + 'last line' }]
  const author = { displayName: 'Me', id: 'a' }
  sheet.cellThreads = [{ row: 2, col: 0, resolved: false, root: { author, id: 'r', text: 'discussion' }, replies: [{ author, id: 'm', text: 'answer' }] }]
  settings.layout.maxRowsEachPage = 2
  settings.sheets = { s: { firstPageNumber: 4, repeatRows: { start: 0, end: 0 }, cellComments: 'atEnd',
    printAreas: [{ startRow: 0, endRow: 3, startCol: 0, endCol: 0 }] } }
  const prepared = await prepareSheetPrint(workbook, settings)
  try {
    const pages = prepared.plan.pages, extra = pages.filter(page => !page.fragments.length)
    const labels = extra.flatMap(page => commentLabels(prepared, page))
    assert.ok(extra.length >= 3); assert.equal(labels.filter(text => text === 'one note').length, 1)
    assert.equal(labels.filter(text => text === 'long').length, 180)
    assert.ok(labels.includes('last line')); assert.ok(labels.includes('discussion')); assert.ok(labels.includes('answer'))
    assert.ok(pages.every((page, index) => page.sheetNumber === 4 + index && page.total === pages.length))
    await assert.rejects(prepareSheetPrint(workbook, settings, { maxPages: pages.length - 1 }), /SHEET_PRINT_LIMIT/)
    const controller = new AbortController()
    await assert.rejects(prepareSheetPrint(workbook, settings, { signal: controller.signal,
      assertPrintTargets() { controller.abort() } }), { name: 'AbortError' })
  } finally { prepared.dispose() }
})

test('a merged pinned note follows its upper-right corner across pages and reauthorizes the entire merge', async () => {
  const { workbook, sheet, settings } = sample()
  const merged = { startRow: 0, endRow: 0, startCol: 0, endCol: 2 }
  sheet.mergedRanges = [merged]
  sheet.cellNotes = [{ row: 0, col: 0, author: 'User', visible: true, text: 'pinned' }]
  settings.layout.maxColumnsEachPage = 2
  settings.sheets = { s: { cellComments: 'asDisplayed', printAreas: [merged] } }
  const checks = []
  const prepared = await prepareSheetPrint(workbook, settings, { assertPrintTargets(targets) { checks.push(targets) } })
  try {
    assert.equal(prepared.plan.pages.length, 2)
    const [left, right] = prepared.plan.pages
    assert.ok(!commentLabels(prepared, left).includes('pinned'))
    checks.length = 0
    assert.equal(commentLabels(prepared, right).filter(label => label === 'pinned').length, 1)
    assert.ok(checks.some(targets => targets.length === 1 && targets[0].range.startCol === 0 && targets[0].range.endCol === 2))
  } finally { prepared.dispose() }
})

test('a pinned note projects its VML offset in the owner page without changing the authorized cell', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.cellNotes = [{ row: 0, col: 0, author: 'user', visible: true, text: 'placed', anchor: [1, 7, 1, 3, 5, 7, 5, 3] }]
  settings.sheets = { s: { cellComments: 'asDisplayed', printAreas: [{ startRow: 0, endRow: 8, startCol: 0, endCol: 8 }] } }
  const prepared = await prepareSheetPrint(workbook, settings)
  try {
    const page = prepared.plan.pages[0], fragment = page.fragments[0]
    const output = createSheetPrintPageScene(prepared, page)
    try {
      const line = output.scene.commands.find(item => item.kind === 'text' && item.text === 'placed')
      assert.ok(Math.abs(line.clip.x - fragment.rect.x - (47 - fragment.sourceX) * page.scale - 8) < 1e-5)
      assert.ok(Math.abs(line.clip.y - fragment.rect.y - (23 - fragment.sourceY) * page.scale - 8) < 1e-5)
    } finally { output.dispose() }
  } finally { prepared.dispose() }
})


test('appendix retains the original address for a partially hidden merge and skips fully hidden notes', async () => {
  const { workbook, sheet, settings } = sample()
  const merged = { startRow: 0, endRow: 2, startCol: 0, endCol: 2 }
  sheet.mergedRanges = [merged]
  sheet.hiddenRows = [0, 3]
  sheet.hiddenColumns = [0]
  sheet.cellNotes = [{ row: 0, col: 0, author: 'Alice', visible: false, text: 'partial' },
    { row: 3, col: 1, author: 'Bob', visible: true, text: 'fully hidden' }]
  settings.sheets = { s: { cellComments: 'atEnd', printAreas: [{ ...merged, endRow: 4 }] } }
  const prepared = await prepareSheetPrint(workbook, settings)
  try {
    const labels = prepared.plan.pages.filter(page => !page.fragments.length).flatMap(page => commentLabels(prepared, page))
    assert.equal(labels.filter(label => label === 'partial').length, 1)
    assert.ok(labels.includes('A1  Alice'))
    assert.ok(!labels.includes('fully hidden'))
  } finally { prepared.dispose() }
})


test('a repeated corner note uses the independent body slices for its native origin', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.cellNotes = [{ row: 0, col: 0, author: 'A', visible: true, text: 'corner', anchor: [5, 6, 6, 3, 9, 6, 10, 3] }]
  settings.sheets = { s: { cellComments: 'asDisplayed', repeatRows: { start: 0, end: 0 }, repeatColumns: { start: 0, end: 0 },
    printAreas: [{ startRow: 6, endRow: 11, startCol: 5, endCol: 10 }] } }
  const prepared = await prepareSheetPrint(workbook, settings)
  try {
    const page = prepared.plan.pages[0], body = page.fragments.find(fragment => !fragment.repeatRow && !fragment.repeatColumn)
    const output = createSheetPrintPageScene(prepared, page)
    try {
      const lines = output.scene.commands.filter(command => command.kind === 'text' && command.text === 'corner')
      assert.equal(lines.length, 1)
      assert.ok(Math.abs(lines[0].clip.x - body.rect.x - 6 * page.scale - 8) < 1e-5)
      assert.ok(Math.abs(lines[0].clip.y - body.rect.y - 3 * page.scale - 8) < 1e-5)
    } finally { output.dispose() }
  } finally { prepared.dispose() }
})

test('an appendix includes a merge intersected only by its interior once and authorizes the original range', async () => {
  const { workbook, sheet, settings } = sample()
  const merge = { startRow: 0, endRow: 4, startCol: 0, endCol: 4 }
  sheet.mergedRanges = [merge]
  sheet.cellNotes = [{ row: 0, col: 0, author: 'Alice', visible: false, text: 'included' },
    { row: 1, col: 6, author: 'Bob', visible: true, text: 'unrelated' }]
  settings.layout.area = 'CurrentSelection'
  settings.sheets = { s: { cellComments: 'atEnd' } }
  const selections = [{ sheetId: 's', ranges: [1, 3].map(i => ({ startRow: i, endRow: i, startCol: i, endCol: i })) }]
  const checks = []
  const prepared = await prepareSheetPrint(workbook, settings, { selections, assertPrintTargets: targets => checks.push(...targets) })
  try {
    checks.length = 0
    const labels = prepared.plan.pages.filter(page => !page.fragments.length).flatMap(page => commentLabels(prepared, page))
    assert.equal(labels.filter(label => label === 'included').length, 1)
    assert.ok(labels.includes('A1  Alice'))
    assert.ok(!labels.includes('unrelated'))
    assert.ok(checks.some(({ range }) => range.startRow === 0 && range.endRow === 4 && range.startCol === 0 && range.endCol === 4))
  } finally { prepared.dispose() }
})

test('whole-sheet comment appendices include isolated authors without extending the physical grid', async () => {
  const { workbook, sheet, settings } = sample()
  const author = { displayName: 'R', id: 'u' }
  sheet.cellNotes = [{ row: 500000, col: 0, author: 'N', visible: false, text: 'distant note' }]
  sheet.cellThreads = [{ row: 600000, col: 0, resolved: false, root: { author, id: 'root', text: 'distant thread' }, replies: [] }]
  settings.sheets = { s: { cellComments: 'atEnd' } }
  const prepared = await prepareSheetPrint(workbook, settings, { maxPages: 2 })
  try {
    assert.equal(prepared.plan.pages.length, 2)
    assert.equal(prepared.plan.pages[0].fragments[0].range.endRow, 0)
    const labels = commentLabels(prepared, prepared.plan.pages[1])
    assert.ok(labels.includes('distant note') && labels.includes('distant thread'))
    assert.ok(labels.indexOf('A500001  N') < labels.indexOf('A600001  R'))
  } finally { prepared.dispose() }
  await assert.rejects(prepareSheetPrint(workbook, settings, { assertPrintTargets(targets) {
    if (targets.some(target => target.range.endRow >= 500000)) throw new Error('author denied')
  } }), /author denied/)
  settings.sheets.s.printAreas = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }]
  const restricted = await prepareSheetPrint(workbook, settings)
  try { assert.equal(restricted.plan.pages.length, 1) } finally { restricted.dispose() }
})

test('as-displayed automatic bounds include visible standalone authors and respect hidden-axis settings', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.cellNotes = [
    { row: 5, col: 2, visible: true, author: 'A', text: 'first', anchor: [10, 0, 11, 0, 15, 0, 16, 0] },
    { row: 8, col: 4, visible: true, author: 'B', text: 'second' },
    { row: 19, col: 18, visible: false, author: 'C', text: 'never' },
  ]
  sheet.hiddenRows = [8]
  for (const includeHiddenRows of [false, true]) {
    settings.sheets = { s: { cellComments: 'asDisplayed', render: { includeHiddenRows } } }
    const prepared = await prepareSheetPrint(workbook, settings)
    try {
      const [range] = prepared.plan.sheets.get('s').ranges
      assert.equal(range.endRow, includeHiddenRows ? 8 : 5)
      assert.equal(range.endCol, includeHiddenRows ? 4 : 2)
      const labels = prepared.plan.pages.flatMap(page => commentLabels(prepared, page))
      assert.ok(labels.includes('first'))
      assert.equal(labels.includes('second'), includeHiddenRows)
      assert.ok(!labels.includes('never'))
    } finally { prepared.dispose() }
  }
})

test('a hidden automatic grid can print a visible note and thread as its only page', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.hiddenRows = [0, 5]
  sheet.cellNotes = [{ row: 5, col: 0, visible: true, text: 'hidden' }, { row: 900000, col: 7, visible: false, text: 'far away' }]
  sheet.cellThreads = [{ row: 3, col: 2, resolved: false, root: { id: 'root', author: { id: 'u', displayName: 'R' }, text: 'discussion' }, replies: [] }]
  settings.sheets = { s: { cellComments: 'atEnd', firstPageNumber: 4 } }
  const prepared = await prepareSheetPrint(workbook, settings, { maxPages: 1 })
  try {
    assert.equal(prepared.plan.pages.length, 1)
    const [page] = prepared.plan.pages
    assert.equal(page.fragments.length, 0)
    assert.equal(page.sheetNumber, 4)
    const labels = commentLabels(prepared, page)
    assert.ok(labels.includes('discussion') && labels.includes('far away'))
    assert.ok(!labels.includes('hidden'))
  } finally { prepared.dispose() }
  await assert.rejects(prepareSheetPrint(workbook, settings, { assertPrintTargets(targets) {
    if (targets.some(target => target.range.startRow === 3)) throw new Error('thread denied')
  } }), /thread denied/)
  settings.sheets.s.printAreas = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }]
  await assert.rejects(prepareSheetPrint(workbook, settings), error => error.code === 'SHEET_PRINT_EMPTY')
})

test('mixed workbook targets put a single appendix after the last real grid without charging placeholder pages', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.hiddenRows = [0]
  sheet.cellNotes = [{ row: 7, col: 3, visible: false, text: 'outside selection' }]
  settings.layout.area = 'Workbook'
  settings.sheets = { s: { cellComments: 'atEnd', firstPageNumber: 6 } }
  const slice = { id: 's', range: { startRow: 4, endRow: 4, startCol: 2, endCol: 2 } }
  for (const targets of [['s', slice], [slice, 's'], ['s', slice, 's'], ['s', 's']]) {
    settings.layout.subUnitIds = targets
    const maxPages = targets.includes(slice) ? 2 : 1
    const prepared = await prepareSheetPrint(workbook, settings, { maxPages })
    try {
      const { pages } = prepared.plan
      assert.equal(pages.length, maxPages)
      if (maxPages > 1) assert.ok(pages[0].fragments.length)
      assert.equal(pages.at(-1).fragments.length, 0)
      assert.equal(pages.at(-1).sheetNumber, 5 + maxPages)
      assert.equal(pages.flatMap(page => commentLabels(prepared, page)).filter(label => label === 'outside selection').length, 1)
    } finally { prepared.dispose() }
  }
  settings.layout.subUnitIds = ['s', slice]
  await assert.rejects(prepareSheetPrint(workbook, settings, { assertPrintTargets(targets) {
    if (targets.some(target => target.range.startRow === 7)) throw new Error('owner denied')
  } }), /owner denied/)
})


test('appendix owners are reauthorized before handoff and cannot be reassigned by a page or callback', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.cellNotes = [{ row: 500, col: 9, visible: false, text: 'outside owner' }]
  settings.sheets = { s: { cellComments: 'atEnd' } }
  let calls = 0
  await assert.rejects(prepareSheetPrint(workbook, settings, { assertPrintTargets(targets) {
    if (targets.some(target => target.range.startRow === 500) && ++calls === 2) throw new Error('revoked at handoff')
  } }), /revoked at handoff/)
  let deny = false
  const prepared = await prepareSheetPrint(workbook, settings, { assertPrintTargets(targets) {
    for (const target of targets) if (target.range.startRow === 500) {
      if (deny) throw new Error('revoked at draw')
      target.range.startRow = 0
    }
  } })
  try {
    const page = prepared.plan.pages.at(-1)
    assert.ok(commentLabels(prepared, page).includes('outside owner'))
    assert.throws(() => prepared.commentCommands({ ...page, sheetId: 'other' }), error => error.code === 'SHEET_PRINT_STALE')
    deny = true
    assert.throws(() => commentLabels(prepared, page), /revoked at draw/)
  } finally { prepared.dispose() }
})

test('appendix authorization never selects grid resources or lends mutable ranges to the host', async () => {
  const { workbook, sheet, settings } = sample()
  sheet.hiddenRows = [0]
  sheet.cellNotes = [{ row: 7, col: 3, visible: false, text: 'appendix author' }]
  settings.sheets = { s: { cellComments: 'atEnd' } }
  const targets = []
  const prepared = await prepareSheetPrint(workbook, settings, { assertPrintTargets(ranges) {
    for (const target of ranges) { targets.push(target.range.startRow); target.range.startRow = 99 }
  } })
  try {
    assert.ok(prepared.plan.pages.every(page => !page.fragments.length))
    assert.equal(prepared.plan.targets[0].range.startRow, 7)
    assert.ok(commentLabels(prepared, prepared.plan.pages[0]).includes('appendix author'))
    assert.ok(targets.length > 1 && targets.every(row => row === 7))
    assert.equal(readSheetImageResources.mock.calls.length, 0)
  } finally { prepared.dispose() }
})


test('printing resolves the second public body picture even when the first picture is hidden', async () => {
  const { workbook, sheet, settings } = sample()
  const cell = sheetCellBodyFixture()
  const { first, second } = cell.metadata.publicBody.drawings
  first.visible = false
  const resource = { ...second.officeSheetImageResource, id: 'second-print' }
  second.source = resource.source
  second.officeSheetImageResource = resource
  sheet.cells['0:0'] = cell
  const prepared = await prepareSheetPrint(workbook, settings)
  try {
    assert.equal(readSheetImageResources.mock.calls.length, 1)
    assert.deepEqual(readSheetImageResources.mock.calls[0][0].map(image => image.id), ['second-print'])
    assert.equal(prepared.imageSource(resource)?.src, 'decoded')
  } finally { prepared.dispose() }
})

test('a non-selected worksheet cannot force an unrelated drawing scene into a print request', async () => {
  const { workbook, sheet, settings } = sample()
  const other = { ...structuredClone(sheet), id: 'other', name: 'Other' }
  other.shapes = [{ id: 'foreign', sheetId: 'foreign-host' }]
  workbook.sheets.push(other)
  settings.layout.area = 'CurrentSheet'
  const prepared = await prepareSheetPrint(workbook, settings, { activeSheetId: 's' })
  try {
    const page = prepared.plan.pages[0]
    assert.equal(page.sheetId, 's')
    assert.equal(prepared.plan.sourceSheets.find(source => source.id === 'other').cells.A1.rawValue, 'Data')
    const denied = { ...prepared, assertOverlays: () => { throw new Error('revoked overlay') } }
    assert.throws(() => createSheetPrintPageScene(denied, page), /revoked overlay/)
    createSheetPrintPageScene(denied, { ...page, fragments: [] }).dispose()
  } finally { prepared.dispose() }
  await assert.rejects(prepareSheetPrint(workbook, settings, { activeSheetId: other.id }), /SHEET_SHAPE_INVALID/)
})

test('automatic print range skips hidden drawings and still respects an explicit print area', async () => {
  const { settings } = sample(), { workbook, sheet, axes } = sheetImageFixture()
  sheet.cells['0:0'] = createCell(0, 0, 'visible')
  sheet.images = [sheetImageAt('far', axes, { left: 800, top: 820, width: 80, height: 40 }, { visible: false })]
  settings.layout.area = 'CurrentSheet'
  const hidden = await prepareSheetPrint(workbook, settings)
  assert.deepEqual(hidden.plan.sheets.get(sheet.id).ranges, [{ startRow: 0, startCol: 0, endRow: 0, endCol: 0 }])
  assert.equal(decodeSheetImageSource.mock.calls.length, 0); hidden.dispose()
  sheet.images[0].visible = true
  const shown = await prepareSheetPrint(workbook, settings)
  const area = shown.plan.sheets.get(sheet.id).ranges[0]
  assert.ok(area.endRow > 0 && area.endCol > 0); shown.dispose()
  sheet.images[0].visible = false
  settings.sheets = { [sheet.id]: { printAreas: [area] } }
  const explicit = await prepareSheetPrint(workbook, settings)
  assert.deepEqual(explicit.plan.sheets.get(sheet.id).ranges, [area]); explicit.dispose()
})


test('page rendering reauthorizes the original grid and rejects spatial reassignment before drawing', async () => {
  const { workbook, settings } = sample()
  let denied = false
  const output = await prepareSheetPrint(workbook, settings, { assertPrintTargets(targets) {
    if (denied) throw new Error('grid access withdrawn')
    targets[0].range.startRow = 99
  } })
  try {
    const page = output.plan.pages[0]
    assert.equal(page.fragments[0].range.startRow, 0)
    createSheetPrintPageScene(output, page).dispose()
    const altered = structuredClone(page)
    altered.fragments[0].sourceY += 20
    assert.throws(() => createSheetPrintPageScene(output, altered), error => error.code === 'SHEET_PRINT_STALE')
    denied = true
    assert.throws(() => createSheetPrintPageScene(output, page), /grid access withdrawn/)
    await assert.rejects(output.prepareConditionalPage(page), /grid access withdrawn/)
  } finally { output.dispose() }
})

test('nested group visibility controls print extent, media loading and final page projection together', async () => {
  const { settings } = sample(), { workbook, sheet, axes } = sheetImageFixture()
  const frame = { width: 80, height: 40, matrix: { a: 1, b: 0, c: 0, d: 1, e: 600, f: 900 } }
  sheet.cells['0:0'] = createCell(0, 0, 'visible')
  sheet.images = [sheetImageAt('nested', axes, { left: 600, top: 900, width: 80, height: 40 })]
  sheet.drawingState = { version: 1, revision: 0, rootOrder: [{ kind: 'group', id: 'outer' }], groups: [
    { id: 'outer', visible: false, frame, members: [{ kind: 'group', id: 'inner' }] },
    { id: 'inner', frame, members: [{ kind: 'image', id: 'nested' }] },
  ] }
  settings.layout.area = 'CurrentSheet'
  const output = await prepareSheetPrint(workbook, settings)
  try {
    assert.equal(output.plan.sheets.get(sheet.id).ranges[0].endRow, 0)
    assert.equal(decodeSheetImageSource.mock.calls.length, 0)
    const product = createSheetPrintPageScene(output, output.plan.pages[0])
    assert.ok(!product.scene.commands.some(command => command.kind === 'image'))
    product.dispose()
  } finally { output.dispose() }
})

test('a change to the slicer cache after the member request invalidates prepared print labels', async () => {
  const { settings } = sample(), workbook = slicerConnectionsWorkbook(), ids = connectionFixtureIds
  const view = workbook.slicers.find(item => item.id === ids.slicer)
  const cache = workbook.slicerCaches.find(item => item.id === view.cacheId)
  settings.layout.area = 'CurrentSelection'
  const prepared = await prepareSheetPrint(workbook, settings, { activeSheetId: ids.host,
    selections: [{ sheetId: ids.host, ranges: [{ startRow: 4, endRow: 6, startCol: 1, endCol: 2 }] }],
    slicerMemberQueryService: { getSourceMetadata: async () => ({ total: 0 }), getDisplayMemberWindow: async () => ({ items: [], total: 0 }) },
  })
  try {
    cache.revision++
    assert.throws(() => createSheetPrintPageScene(prepared, prepared.plan.pages[0]), error => error.code === 'SHEET_PRINT_STALE')
  } finally { prepared.dispose() }
})


test('a partially visible picture must be authorized to its far edge before decode and on each page', async () => {
  const { settings } = sample(), { workbook, sheet, axes } = sheetImageFixture()
  sheet.cells['0:0'] = createCell(0, 0, 'visible')
  sheet.images = [sheetImageAt('wide', axes, { left: 2, top: 2, width: 640, height: 60 })]
  settings.layout.area = 'CurrentSelection'
  const options = { activeSheetId: sheet.id, selections: [{ sheetId: sheet.id,
    ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }], assertPrintTargets(targets) {
    if (deny && targets.some(target => target.range.endCol > 0)) throw new Error('denied far edge')
  } }
  let deny = true
  await assert.rejects(prepareSheetPrint(workbook, settings, options), /denied far edge/)
  assert.equal(decodeSheetImageSource.mock.calls.length, 0)
  deny = false
  const output = await prepareSheetPrint(workbook, settings, options)
  try {
    deny = true
    assert.throws(() => createSheetPrintPageScene(output, output.plan.pages[0]), /denied far edge/)
  } finally { output.dispose() }
})


test('partial print of a merged cell authorizes the owner before reads, at handoff and on every page', async () => {
  const { workbook, sheet, settings } = sample()
  const merge = { startRow: 0, endRow: 0, startCol: 0, endCol: 1 }, covered = { ...merge, startCol: 1 }
  sheet.mergedRanges = [merge, { ...merge, startRow: 7, endRow: 7 }]
  sheet.cells['0:0'].image = { resource: { id: 'owner', source: 'data:image/png;base64,UE5H', mimeType: 'image/png', width: 10, height: 10 } }
  settings.layout.area = 'CurrentSelection'
  let allowed = false, requests = 0
  const options = { selections: [{ sheetId: 's', ranges: [covered] }], assertPrintTargets(targets) {
    assert.ok(targets.every(t => t.sheetId === 's' && t.range.startRow === 0))
    const owner = targets.find(t => t.range.startCol === 0 && t.range.endCol === 1)
    if (owner) {
      requests++
      owner.range.startCol = 42
      if (!allowed) throw new Error('merge owner denied')
    }
  } }
  await assert.rejects(prepareSheetPrint(workbook, settings, options), /merge owner denied/)
  assert.equal(readSheetImageResources.mock.calls.length, 0)
  allowed = true; requests = 0
  const output = await prepareSheetPrint(workbook, settings, options)
  try {
    assert.ok(requests >= 2)
    assert.equal(merge.startCol, 0)
    assert.deepEqual(output.plan.targets[0].range, covered)
    allowed = false
    assert.throws(() => createSheetPrintPageScene(output, output.plan.pages[0]), /merge owner denied/)
  } finally { output.dispose() }
})

test('hidden legacy pictures and covered copies never schedule print media reads', async () => {
  const { workbook, sheet, settings } = sample()
  const resource = { id: 'shared', source: 'data:image/png;base64,UE5H', mimeType: 'image/png', width: 10, height: 10 }
  sheet.mergedRanges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }]
  sheet.cells['0:0'].image = { id: 'hidden', resource, metadata: { publicDrawing: { visible: false } } }
  sheet.cells['0:1'] = { ...createCell(0, 1, null), image: { id: 'covered', resource } }
  const output = await prepareSheetPrint(workbook, settings)
  try {
    assert.equal(readSheetImageResources.mock.calls.length, 0)
    assert.equal(decodeSheetImageSource.mock.calls.length, 0)
  } finally { output.dispose() }
})
