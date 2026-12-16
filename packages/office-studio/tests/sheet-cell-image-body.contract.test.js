import assert from 'node:assert/strict'
import { afterEach, beforeEach, test, vi } from 'vitest'
import { Window } from 'happy-dom'
import { createCell } from '../src/domain/model.ts'
import { toExcelCellView, toExcelWorkbookView, applyExcelCellView } from '../src/services/excelViewAdapter.ts'
import { sheetCellBodyFixture, sheetImageFixture, sheetImagePng } from './fixtures/sheet-image-fixture.js'
import { sheetBodyPictureLinks, sheetCellRichTextFromPublicBody, synchronizeSheetCellBodyTextStyles } from '../src/features/sheet-images/sheet-cell-body-style.ts'
import { sheetCellImageToPublicBody, sheetCellImagesFromPublicBody, copySheetCellBodyImages, workbookWithPublicSheetImages } from '../src/features/sheet-images/sheet-image-public.ts'
import { sheetCellBodyContent, authoredSheetCellImages } from '../src/features/sheet-images/sheet-cell-body-content.ts'
import { prepareSheetClipboardHtmlImages } from '../src/features/sheet-images/sheet-image-html-preparation.ts'
import { collectSheetCellImages, createSheetImageSaveRequest, sheetImageSaveNames } from '../src/features/sheet-images/sheet-image-save.ts'
import { parseSheetClipboardHtml, sheetClipboardContent } from '../src/features/sheet-workbench/sheet-clipboard-content.ts'
import { captureSheetClipboard } from '../src/features/sheet-workbench/sheet-clipboard.ts'
import { createSheetClipboardPastedCell } from '../src/features/sheet-workbench/sheet-clipboard-cell.ts'
import { clearSpreadsheetCellContent, clearSheetViewCellContent } from '../src/features/sheet-workbench/sheet-clear-command.ts'
import { setSheetCellRichTextFont, clearSheetCellRichTextFonts } from '../src/features/sheet-workbench/sheet-cell-rich-text-style.ts'
import { calculateSheetAxisAutoFit } from '../src/features/sheet-workbench/sheet-auto-fit.ts'
import { createSheetCellBodyCommands } from '../src/rendering/spreadsheet/cell-body.ts'
import { prepareSheetCellImageExport } from '../src/services/office-sheet-cell-images-export.ts'
import { applyImportedWorkbookCellImages } from '../src/parser/workbookImages.ts'

// Unexecuted drafts: real Canvas/WASM/Office acceptance belongs to unified validation.
let clipboardWindow
beforeEach(() => { clipboardWindow = new Window(); vi.stubGlobal('DOMParser', clipboardWindow.DOMParser) })
afterEach(() => { vi.unstubAllGlobals(); clipboardWindow.happyDOM.abort() })
const range = (r = 0, c = 0, er = r, ec = c) => ({ startRow: r, startCol: c, endRow: er, endCol: ec })
const measure = text => [...text].length * 8
const pasteOptions = { rowDelta: 0, columnDelta: 0, date1904: false, region: 'en-US' }

test('UTF-16 public runs and inclusive hyperlinks exclude drawing sentinels from canonical text', () => {
  const body = { body: { dataStream: '😀\u0008A\r\n', textRuns: [{ st: 0, ed: 4, ts: { ff: 'Emoji Font', bl: 1 }, vendorRun: 9 }],
    customRanges: [{ startIndex: 0, endIndex: 3, rangeType: 0, rangeId: 'emoji-link', properties: { url: 'https://example.test', unknown: 1 } }] } }
  const runs = sheetCellRichTextFromPublicBody(body)
  assert.equal(runs.map(run => run.text).join(''), '😀A'); assert.deepEqual(runs.map(run => run.text.length), [2, 1])
  assert.ok(runs.every(run => run.font.bold === true && run.font.family === 'Emoji Font' && run.hyperlink === 'https://example.test'))
  assert.ok(runs.every(run => run.metadata.sheetCellBodyTextRun.vendorRun === 9))
})

test('public body style edits preserve unknown fields and replace known font and hyperlink values', () => {
  const cell = sheetCellBodyFixture(), body = sheetCellImageToPublicBody(cell), first = cell.richText[0]
  synchronizeSheetCellBodyTextStyles(body, [{ text: 'AB', font: { bold: false, family: 'Changed' }, hyperlink: 'https://example.test/changed', metadata: first.metadata },
    { text: 'CD', font: { italic: false } }])
  assert.equal(body.vendorBody, 9); assert.equal(body.body.textRuns[0].ts.ff, 'Changed'); assert.equal(body.body.textRuns[0].ts.bl, 0)
  assert.equal(body.body.textRuns[0].ts.customFont, 7); assert.equal(body.body.textRuns[0].vendorRun, 'first-run')
  // A text-only URL replacement must leave the intervening picture's link intact.
  assert.deepEqual(body.body.customRanges.filter(item => item.rangeType === 0)
    .map(({ startIndex, endIndex, properties }) => [startIndex, endIndex, properties.url, properties.vendorLink]), [
    [0, 0, 'https://example.test/changed', 3], [1, 1, 'https://example.test/link', 3], [2, 2, 'https://example.test/changed', 3],
  ])
  assert.ok(body.body.customRanges.some(item => item.rangeId === 'opaque-range'))
  assert.equal(sheetCellRichTextFromPublicBody(body).map(run => run.text).join(''), 'ABCD')
})

test('public rich text rejects invalid offsets, malformed style arrays and unsafe link ranges', () => {
  for (const inner of [{ textRuns: {} }, { textRuns: [{ st: -1, ed: 1, ts: {} }] }, { textRuns: [{ st: 0, ed: 100, ts: {} }] },
    { customRanges: [{ startIndex: 0, endIndex: NaN, rangeType: 0, properties: { url: 'https://example.test' } }] }]) {
    assert.throws(() => sheetCellRichTextFromPublicBody({ body: { dataStream: 'A\r\n', ...inner } }))
  }
})

test('ordered bodies retain every drawing, source dimension and independent metadata', () => {
  const cell = sheetCellBodyFixture(), content = sheetCellBodyContent(cell)
  assert.equal(content.text, 'ABCD'); assert.deepEqual(content.atoms.map(atom => atom.kind), ['text', 'image', 'text', 'image', 'text'])
  assert.deepEqual(content.atoms.filter(atom => atom.kind === 'image').map(atom => [atom.image.id, atom.width, atom.height]), [['first', 24, 16], ['second', 30, 18]])
  const saved = sheetCellImageToPublicBody(cell), restored = sheetCellImagesFromPublicBody(saved)
  assert.deepEqual(restored.map(image => image.metadata.originalSource), ['https://example.test/first.png', 'https://example.test/second.png'])
  assert.deepEqual(authoredSheetCellImages(cell).map(image => image.id), ['first', 'second'])
})

test('a body cannot bind the same drawing twice or assign two drawings to one sentinel', () => {
  for (const extra of [{ startIndex: 4, blockId: 'first', blockType: 0 }, { startIndex: 1, blockId: 'second', blockType: 0 }]) {
    const cell = sheetCellBodyFixture(); cell.metadata.publicBody.body.customBlocks.push(extra)
    assert.throws(() => sheetCellBodyContent(cell), /唯一/)
  }
})

test('body copy remaps every drawing identity and the containing body owners', () => {
  const cell = sheetCellBodyFixture(), previous = sheetCellImageToPublicBody(cell)
  copySheetCellBodyImages(cell)
  const body = sheetCellImageToPublicBody(cell), ids = Object.keys(body.drawings)
  assert.equal(ids.length, 2); assert.ok(ids.every(id => !Object.hasOwn(previous.drawings, id)))
  assert.notEqual(body.id, previous.id)
  for (const [id, drawing] of Object.entries(body.drawings)) { assert.equal(drawing.drawingId, id); assert.equal(drawing.unitId, body.id); assert.equal(drawing.subUnitId, body.id) }
  assert.deepEqual(body.body.customBlocks.map(block => block.blockId), body.drawingsOrder)
  assert.equal(sheetCellBodyContent(cell).text, 'ABCD')
})

test('a rich cell without pictures emits a real public body for save and reopening', () => {
  const { workbook, sheet } = sheetImageFixture(), cell = createCell(0, 0, 'AB')
  cell.richText = [{ text: 'A', font: { bold: true } }, { text: 'B', hyperlink: 'https://example.test', font: { italic: true } }]; sheet.cells[cell.id] = cell
  const snapshot = workbookWithPublicSheetImages(workbook), body = snapshot.sheets.source.cellData['0']['0'].p
  assert.equal(body.body.dataStream, 'AB\r\n'); assert.equal(body.body.textRuns.length, 2)
  const runs = sheetCellRichTextFromPublicBody(body)
  assert.equal(runs[0].font.bold, true); assert.equal(runs[1].font.italic, true); assert.equal(runs[1].hyperlink, 'https://example.test')
  assert.equal(cell.metadata?.publicBody, undefined)
})

test('native rich-font aliases are cleared or replaced without resurrecting old Office font values', () => {
  const runs = [{ text: 'A', font: { name: 'Native Old', sizePt: 24, strikethrough: true, vendorFont: 7 }, metadata: { nativeAuthor: 3 } }]
  const cleared = clearSheetCellRichTextFonts(runs)
  assert.equal(cleared.changed, true); assert.deepEqual(cleared.runs[0].font, { vendorFont: 7 })
  const family = setSheetCellRichTextFont(runs, 'family', 'Current'), resetSize = setSheetCellRichTextFont(family.runs, 'size', null)
  assert.equal(resetSize.runs[0].font.family, 'Current'); assert.equal(resetSize.runs[0].font.name, undefined); assert.equal(resetSize.runs[0].font.sizePt, undefined)
  const body = sheetCellImageToPublicBody({ richText: resetSize.runs })
  assert.equal(body.body.textRuns[0].ts.ff, 'Current'); assert.equal(body.body.textRuns[0].ts.fs, undefined)
  assert.equal(runs[0].font.name, 'Native Old'); assert.equal(resetSize.runs[0].metadata.nativeAuthor, 3)
})

test('values paste retains the complete body and destination format while text replacement invalidates proofs', () => {
  const source = sheetCellBodyFixture(), target = createCell(4, 3, 'old'); target.style.fill = '#00ff00'
  const pasted = createSheetClipboardPastedCell(source, target, { row: 4, col: 3 }, 'values', pasteOptions)
  assert.equal(pasted.value, 'ABCD'); assert.equal(pasted.style.fill, '#00ff00'); assert.equal(authoredSheetCellImages(pasted).length, 2)
  assert.ok(authoredSheetCellImages(pasted).every(image => !['first', 'second'].includes(image.id)))
  pasted.metadata.officeCellBodySource = { version: 1, nativeIds: [1, 2] }; pasted.metadata.officeSheetCellImageProjection = { version: 1 }
  const plain = createSheetClipboardPastedCell(createCell(0, 0, 'replacement'), pasted, { row: 4, col: 3 }, 'values', pasteOptions)
  for (const key of ['publicBody', 'officeCellBodySource', 'officeSheetCellImageProjection']) assert.equal(plain.metadata[key], undefined)
  assert.equal(plain.image, undefined); assert.equal(plain.value, 'replacement')
})

test('content clear and view replacement invalidate author body, original HTML and native layout proofs', () => {
  const source = sheetCellBodyFixture()
  Object.assign(source.metadata, { officeCellBodySource: { version: 1, nativeIds: [1] }, officeSheetCellImageProjection: { version: 1 }, clipboardHtml: '<b>old</b>', clipboardHtmlOriginal: '<b>original</b>', retainedAuthor: 9 })
  const view = toExcelCellView(source), results = [clearSpreadsheetCellContent(source), clearSheetViewCellContent(view),
    applyExcelCellView({ row: 0, col: 0 }, { ...view, value: 'new', rawValue: 'new', image: null, richText: null }, source)]
  for (const result of results) {
    for (const key of ['publicBody', 'officeCellBodySource', 'officeSheetCellImageProjection', 'clipboardHtml', 'clipboardHtmlOriginal']) assert.equal(result.metadata[key], undefined)
    assert.equal(result.metadata.retainedAuthor, 9); assert.ok(!result.image)
  }
  assert.ok(source.metadata.publicBody)
})

test('prepared HTML preserves two inline images, text styles and original sources while removing srcset', async () => {
  const input = `<table><tr><td><b>A</b><img src="${sheetImagePng}" width="24" height="16" srcset="https://example.test/unprepared.png 2x">BC<img src="${sheetImagePng}" style="width:30px;height:18px">D</td></tr></table>`, progress = []
  const prepared = await prepareSheetClipboardHtmlImages(input, { progress: (done, total) => progress.push([done, total]) })
  assert.deepEqual(progress, [[1, 2], [2, 2]])
  const preparedDocument = new DOMParser().parseFromString(prepared, 'text/html')
  assert.ok([...preparedDocument.querySelectorAll('img')].every(image => !image.hasAttribute('srcset')))
  const clipboard = parseSheetClipboardHtml(prepared), cell = clipboard.cells['0:0'], content = sheetCellBodyContent(cell)
  assert.equal(content.text, 'ABCD'); assert.equal(content.images.length, 2)
  assert.equal(cell.richText[0].text, 'A'); assert.equal(cell.richText[0].font.bold, true)
  assert.equal(sheetCellImageToPublicBody(cell).body.textRuns[0].ts.bl, 1)
  assert.deepEqual(content.atoms.filter(atom => atom.kind === 'image').map(atom => [atom.width, atom.height]), [[24, 16], [30, 18]])
  assert.ok(cell.metadata.clipboardHtmlOriginal.includes('srcset'))
  assert.ok(content.images.every(image => image.metadata.clipboardHtmlImage.originalSource === sheetImagePng))
})

test('ordered HTML serialization and save-image names preserve every author picture', () => {
  const { workbook, sheet } = sheetImageFixture(), cell = sheetCellBodyFixture(); sheet.cells[cell.id] = cell
  const clipboard = captureSheetClipboard(workbook, { unitId: workbook.id, sheetId: sheet.id, range: range() })
  const serialized = sheetClipboardContent(clipboard), doc = new DOMParser().parseFromString(serialized.html, 'text/html')
  assert.equal(serialized.plain, 'ABCD'); assert.equal(doc.querySelectorAll('td img').length, 2)
  assert.deepEqual([...doc.querySelectorAll('td img')].map(image => [image.getAttribute('width'), image.getAttribute('height')]), [['24', '16'], ['30', '18']])
  const entries = collectSheetCellImages(sheet, [range()]), request = createSheetImageSaveRequest(sheet, [range()], entries)
  assert.deepEqual(sheetImageSaveNames(request, { fileNameParts: ['cellAddress'] }), ['A1.png', 'A1_1.png'])
})

test('Canvas body painting carries drawing identity, rotation, opacity and crop through zoom', () => {
  const cell = sheetCellBodyFixture(), first = cell.metadata.publicBody.drawings.first
  first.srcRect = { left: 6, right: 3, top: 2, bottom: 1 }; first.transform.angle = 30; first.transform.flipX = true; first.opacity = 0.25
  const create = zoom => createSheetCellBodyCommands({ cell: toExcelCellView(cell), rect: { x: 0, y: 0, width: 500 * zoom, height: 120 * zoom },
    clip: { x: 20, y: 10, width: 300, height: 90 }, zoom, measure, imageSource: (resource, image) => ({ resource, drawingId: image.id }) })
  const commands = create(1).filter(command => command.kind === 'image'), enlarged = create(2).filter(command => command.kind === 'image')
  assert.deepEqual(commands.map(command => command.source.drawingId), ['first', 'second']); assert.equal(commands[0].rotation, 30)
  assert.equal(commands[0].flipX, true); assert.equal(commands[0].opacity, 0.25); assert.deepEqual(commands[0].clip, { x: 20, y: 10, width: 300, height: 90 })
  assert.deepEqual(commands[0].sourceRect, enlarged[0].sourceRect); assert.equal(enlarged[0].width, commands[0].width * 2)
})

test('body pictures contribute real width and height to shared auto-fit', () => {
  const { workbook, sheet } = sheetImageFixture(), cell = sheetCellBodyFixture(); sheet.cells[cell.id] = cell
  const view = toExcelWorkbookView(workbook).sheets.find(sheet => sheet.id === 'source')
  const width = calculateSheetAxisAutoFit(view, 'column', 0, { measure }), height = calculateSheetAxisAutoFit(view, 'row', 0, { measure })
  assert.ok(width >= 24 + 30 + 4 * 8 + 12); assert.ok(height >= 18 + 6)
})

test('native image export keeps separate drawing identities when both pictures share one resource', async () => {
  const { workbook, sheet } = sheetImageFixture(), cell = sheetCellBodyFixture(); sheet.defaultColumnWidth = 400; sheet.defaultRowHeight = 120; sheet.cells[cell.id] = cell
  const before = JSON.stringify(workbook), prepared = await prepareSheetCellImageExport(workbook), pictures = prepared.sheets[0].cells[cell.id].metadata.officeSheetCellImageProjection.pictures
  assert.deepEqual(pictures.map(picture => picture.drawingId), ['first', 'second']); assert.ok(pictures.every(picture => picture.visible))
  assert.ok(pictures[0].geometry.matrix.e < pictures[1].geometry.matrix.e); assert.equal(JSON.stringify(workbook), before)
})

test('hidden merged follower images receive complete invisible native projections', async () => {
  const { workbook, sheet } = sheetImageFixture(), cell = sheetCellBodyFixture(0, 1); sheet.cells[cell.id] = cell; sheet.mergedRanges = [range(0, 0, 0, 1)]
  const prepared = await prepareSheetCellImageExport(workbook), pictures = prepared.sheets[0].cells[cell.id].metadata.officeSheetCellImageProjection.pictures
  assert.equal(pictures.length, 2); assert.ok(pictures.every(picture => picture.visible === false)); assert.ok(prepared.sheets[0].cells[cell.id].metadata.publicBody)
})

test('cancelled native image preparation leaves the source model untouched', async () => {
  const { workbook, sheet } = sheetImageFixture(), cell = sheetCellBodyFixture(); sheet.cells[cell.id] = cell
  const before = JSON.stringify(workbook), controller = new AbortController(); controller.abort()
  await assert.rejects(() => prepareSheetCellImageExport(workbook, { signal: controller.signal }), error => error.name === 'AbortError')
  assert.equal(JSON.stringify(workbook), before)
})

test('current native rich formatting wins over retained body styles and survives public save', () => {
  const author = sheetCellBodyFixture(), native = createCell(0, 0, 'ABCD'), runs = [{ text: 'ABCD', font: { name: 'Native Changed', sizePt: 18, bold: false } }]
  native.richText = runs
  applyImportedWorkbookCellImages(native, { metadata: { ...author.metadata, officeCellBodySource: { version: 1, nativeIds: [1, 2] } }, image: author.image })
  assert.deepEqual(native.richText, runs)
  const body = sheetCellImageToPublicBody(native); assert.equal(body.body.textRuns[0].ts.ff, 'Native Changed'); assert.equal(body.body.textRuns[0].ts.fs, 18)
  assert.equal(body.body.textRuns[0].ts.bl, 0); assert.equal(body.body.textRuns[0].ts.it, undefined)
})

test('current plain native text clears the retained body font fields', () => {
  const author = sheetCellBodyFixture(), native = createCell(0, 0, 'ABCD')
  applyImportedWorkbookCellImages(native, { metadata: { ...author.metadata, officeCellBodySource: { version: 1, nativeIds: [1, 2] } }, image: author.image })
  const body = sheetCellImageToPublicBody(native)
  assert.deepEqual(body.body.textRuns.map(({ st, ed, ts }) => [st, ed, ts.ff, ts.bl, ts.it]), [
    [0, 1, undefined, undefined, undefined], [1, 2, 'Body Font', 1, undefined],
    [2, 4, undefined, undefined, undefined], [4, 5, undefined, undefined, 1], [5, 6, undefined, undefined, undefined],
  ])
  assert.equal(native.richText, undefined); assert.equal(body.vendorBody, 9)
})

test('out-of-order links agree across text and image slots and preserve native tooltip spelling', () => {
  const value = { body: { dataStream: 'a\u0008bc\r\n', customRanges: [
    { startIndex: 1, endIndex: 2, rangeId: 'inner', rangeType: 0, properties: { url: 'https://inner.test', _xlsxHyperlinkTooltip: 'tip' } },
    { startIndex: 0, endIndex: 3, rangeId: 'outer', rangeType: 0, properties: { url: 'https://outer.test' } },
  ] } }
  const original = structuredClone(value.body.customRanges), runs = sheetCellRichTextFromPublicBody(value)
  assert.deepEqual(runs.map(run => [run.text, run.hyperlinkId]), [['a', 'outer'], ['b', 'inner'], ['c', 'outer']])
  synchronizeSheetCellBodyTextStyles(value, runs)
  assert.deepEqual(value.body.customRanges, original)
  assert.deepEqual(sheetBodyPictureLinks(value.body).get(1), original[0])
  assert.deepEqual(sheetCellRichTextFromPublicBody(value).map(run => [run.text, run.hyperlinkId, run.hyperlinkTooltip]),
    [['a', 'outer', undefined], ['b', 'inner', 'tip'], ['c', 'outer', undefined]])
})

test('font edits keep differing extension fields on adjacent same-ID text and drawing ranges', () => {
  const value = { body: { dataStream: 'a\u0008bc\r\n', customRanges: [0, 1, 2, 3].map(at => ({
    startIndex: at, endIndex: at, rangeId: 'shared', rangeType: 0, vendor: at > 1 ? 'second' : 'first',
    properties: { url: 'https://example.test', vendor: { id: at === 0 ? 1 : 2 } },
  })) } }
  const original = structuredClone(value.body.customRanges), runs = sheetCellRichTextFromPublicBody(value)
  synchronizeSheetCellBodyTextStyles(value, runs.map(run => ({ ...run, font: { italic: true } })))
  assert.deepEqual(value.body.customRanges, original)
  assert.ok(sheetCellRichTextFromPublicBody(value).every(run => run.font.italic))
  // Rebuild only after a target change, joining adjacent runs with identical extension fields.
  synchronizeSheetCellBodyTextStyles(value, runs.map(run => ({ ...run, hyperlink: 'https://changed.test' })))
  assert.deepEqual(value.body.customRanges.map(r => [r.startIndex, r.endIndex, r.vendor, r.properties.vendor.id]),
    [[0, 0, 'first', 1], [1, 1, 'first', 2], [2, 3, 'second', 2]])
  assert.deepEqual(value.body.customRanges.map(r => r.properties.url), ['https://changed.test', 'https://example.test', 'https://changed.test'])
})


test('font edits skip drawing slots and keep original paragraph metadata through repeated projection', () => {
  const body = { dataStream: '😀\u0008\u0008A\r\n', textRuns: [
    { st: 0, ed: 7, ts: { ff: 'Original' }, vendor: 7 },
    { st: 2, ed: 3, ts: { opaque: 3 }, slot: 'first' },
  ] }
  const runs = [{ text: '😀A', font: { family: 'Edited' }, hyperlink: '#A2' }]
  for (let pass = 0; pass < 2; pass++) {
    synchronizeSheetCellBodyTextStyles({ body }, runs)
    assert.deepEqual(body.textRuns.map(({ st, ed, ts }) => [st, ed, ts.ff]), [
      [0, 2, 'Edited'], [2, 3, 'Original'], [2, 3, undefined], [3, 4, 'Original'], [4, 5, 'Edited'], [5, 7, 'Original'],
    ])
    assert.equal(body.textRuns[2].slot, 'first')
    assert.equal(body.textRuns.at(-1).vendor, 7)
    assert.deepEqual(body.customRanges.map(link => [link.startIndex, link.endIndex]), [[0, 1], [4, 4]])
    assert.deepEqual(sheetCellRichTextFromPublicBody({ body }).map(run => run.text), ['😀', 'A'])
  }
})
