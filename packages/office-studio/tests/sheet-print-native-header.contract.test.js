import assert from 'node:assert/strict'
import { test } from 'vitest'
import { nativeHeaderSample } from './fixtures/sheet-print-native-header.js'
import { nativePrintHeaderCommands, nativePrintHeaderResources } from '../src/features/sheet-print/sheet-print-native-header.ts'
import { sheetPrintNativeHeader, unresolvedSheetPrintSource } from '../src/features/sheet-print/sheet-print-office-source.ts'
import { readNativePrintHeader, printHeaderDrawingFingerprint } from '../src/parser/workbookPrintHeader.ts'
import { applyImportedWorkbookPrintSettings } from '../src/parser/workbookPrintSettings.ts'

function context(settings) {
  return { now: new Date(2026, 11, 8), workbookName: 'Native book', page: { sheetId: 's', sheetName: 'Data', number: 7, total: 9, sheetNumber: 7, sheetTotal: 3,
    size: { w: 600, h: 800 }, margin: { top: 80, bottom: 80, left: 40, right: 60 }, scale: 0.5, render: settings.render } }
}
test('native header DTO validates parser fingerprints, media identity and stale XML', () => {
  const { native, header } = nativeHeaderSample()
  assert.equal(printHeaderDrawingFingerprint('hello'), 'a430d84680aabd0b')
  assert.equal(readNativePrintHeader(header, native), header)
  assert.equal(readNativePrintHeader({ ...header, sourceMargins: '<pageMargins/>' }, native), undefined)
  assert.equal(readNativePrintHeader(header, { ...native, headerFooterDrawing: { ...native.headerFooterDrawing, drawingXml: '<xml/>' } }), undefined)
  header.pictures.LH.fingerprint = '0000000000000000'; assert.equal(readNativePrintHeader(header, native), undefined)
})
test('native header import keeps a validated independent DTO after sheet identity rebinding', () => {
  const { workbook, sheet, native, header, settings } = nativeHeaderSample(), baseline = sheet.metadata.printOfficeSource.baseline
  const raw = { version: 1, settings, sheets: [{ id: 'office-1', officeSheetId: 1, sheetName: sheet.name, native, nativeHeaderFooter: header, baseline, unresolved: ['SHEET_PRINT_NATIVE_RICH_HEADER'] }] }
  applyImportedWorkbookPrintSettings(workbook, raw, [])
  assert.deepEqual(sheet.metadata.printOfficeSource.nativeHeaderFooter, header)
  header.headerMargin = -1
  assert.equal(sheet.metadata.printOfficeSource.nativeHeaderFooter.headerMargin, 24)
  assert.throws(() => applyImportedWorkbookPrintSettings(workbook, raw, []), /SHEET_PRINT_SOURCE_INVALID/)
})
test('native header image keeps physical extent, source crop, full-width portion alignment and footer distance', () => {
  const { settings, native, header } = nativeHeaderSample(), image = {}, prepared = nativePrintHeaderResources(header, native)
  const commands = nativePrintHeaderCommands(context(settings), prepared, 2, () => image)
  const picture = commands.find(command => command.kind === 'image')
  assert.equal(picture.source, image); assert.deepEqual([picture.x, picture.y, picture.width, picture.height], [40, 24, 40, 20])
  assert.deepEqual(picture.sourceRect, { x: 0.25, y: 0, width: 0.75, height: 0.9 })
  const center = commands.find(command => command.text === 'Center'), right = commands.find(command => command.text === '7'), footer = commands.find(command => command.text === '9')
  assert.ok(center.x > 250 && center.x < 290); assert.ok(right.x > 530)
  assert.ok(footer.y < 752 && footer.y > 730)
  header.scaleWithDoc = false
  const unscaled = nativePrintHeaderCommands(context(settings), prepared, 2, () => image).find(command => command.kind === 'image')
  assert.deepEqual([unscaled.width, unscaled.height], [80, 40])
})
test('native first and even pages follow physical sheet index regardless of printed number', () => {
  const { settings, native, header } = nativeHeaderSample(), prepared = nativePrintHeaderResources(header, native)
  assert.deepEqual(nativePrintHeaderCommands(context(settings), prepared, 0, () => ({})).filter(command => command.kind === 'text').map(command => command.text), ['First'])
  assert.deepEqual(nativePrintHeaderCommands(context(settings), prepared, 1, () => ({})).filter(command => command.kind === 'text').map(command => command.text), ['Even'])
})

test('native page fields use the worksheet start number independently of preceding sheets', () => {
  const { settings, native, header } = nativeHeaderSample(), ctx = context(settings)
  ctx.page.number = 12; ctx.page.sheetNumber = 4
  const commands = nativePrintHeaderCommands(ctx, nativePrintHeaderResources(header, native), 2, () => ({}))
  assert.ok(commands.some(command => command.kind === 'text' && command.text === '4'))
  assert.ok(!commands.some(command => command.kind === 'text' && command.text === '12'))
  assert.ok(commands.some(command => command.kind === 'text' && command.text === '9'), 'total pages still describes the complete print job')
})
test('author header edits supersede native media and reverting restores it without touching the native source', () => {
  const { workbook, settings, native } = nativeHeaderSample(), original = JSON.stringify(native)
  assert.ok(sheetPrintNativeHeader(workbook, 's', settings))
  settings.render.headerFooterSetting.topLeft = 'Authored'
  assert.equal(sheetPrintNativeHeader(workbook, 's', settings), undefined)
  assert.deepEqual(unresolvedSheetPrintSource(workbook, 's', settings), [])
  settings.render.headerFooterSetting.topLeft = ''
  assert.ok(sheetPrintNativeHeader(workbook, 's', settings)); assert.equal(JSON.stringify(native), original)
})
test('native header readiness never clears dynamic print-area diagnostics and stale projection stays blocked', () => {
  const { workbook, sheet, settings, native } = nativeHeaderSample()
  sheet.metadata.printOfficeSource.unresolved.push('SHEET_PRINT_NATIVE_DYNAMIC_AREA')
  assert.deepEqual(unresolvedSheetPrintSource(workbook, 's', settings, true), ['SHEET_PRINT_NATIVE_DYNAMIC_AREA'])
  native.nodes.headerFooter += ' '
  assert.equal(sheetPrintNativeHeader(workbook, 's', settings), undefined)
  assert.equal(unresolvedSheetPrintSource(workbook, 's', settings).length, 3)
})

test('supported plain native headers retain their margin and scale even without unresolved diagnostics', () => {
  const { workbook, sheet, header, settings } = nativeHeaderSample()
  sheet.metadata.printOfficeSource.unresolved = []
  header.differentFirst = false; header.differentOddEven = false
  header.sections.oddHeader = [[], [header.sections.oddHeader[1][0]], []]
  const selected = sheetPrintNativeHeader(workbook, 's', settings)
  assert.ok(selected, 'a supported native header must not need a warning to retain native layout')
  const commands = nativePrintHeaderCommands(context(settings), nativePrintHeaderResources(selected.header, selected.native), 0, () => ({}))
  const text = commands.find(command => command.kind === 'text' && command.text === 'Center')
  assert.equal(text.font, '8px "Arial"')
  assert.equal(text.clip.y, 24)
  settings.render.headerFooterSetting.topCenter = 'Changed'
  assert.equal(sheetPrintNativeHeader(workbook, 's', settings), undefined, 'an explicit author edit still replaces the native projection')
})
test('native missing decoded media refuses a partial page and malformed crops refuse projection', () => {
  const { header, native, settings } = nativeHeaderSample()
  assert.throws(() => nativePrintHeaderCommands(context(settings), nativePrintHeaderResources(header, native), 2, () => undefined), /SHEET_PRINT_MEDIA/)
  header.pictures.LH.crop = [0.6, 0, 0.5, 0]
  assert.equal(readNativePrintHeader(header, native), undefined)
})
test('native header resource dimensions come from encoded media independently of VML print size', () => {
  const { header, native } = nativeHeaderSample(), prepared = nativePrintHeaderResources(header, native), resource = prepared.images.get('LH')
  assert.equal(resource.width, 1); assert.equal(resource.height, 1)
  assert.equal(header.pictures.LH.width, 80); assert.equal(header.pictures.LH.height, 40)
  assert.equal(resource.byteLength, Buffer.from(native.headerFooterDrawing.images[0].dataBase64, 'base64').length)
})
test('native header wraps overflowing text on the full margin width while retaining explicit line breaks', () => {
  const { header, native, settings } = nativeHeaderSample(), ctx = context(settings)
  header.sections.oddHeader = [[], [header.sections.oddHeader[1][0]], []]
  header.sections.oddHeader[1][0].text = 'Long header '.repeat(20) + '\nFinal'
  ctx.page.size.w = 200
  const output = nativePrintHeaderCommands(ctx, nativePrintHeaderResources(header, native), 2, () => ({})).filter(command => command.kind === 'text' && command.text !== '9')
  assert.ok(new Set(output.map(command => command.y)).size > 5)
  assert.equal(output.map(command => command.text).join(''), 'Long header '.repeat(20) + 'Final')
  assert.ok(output.every(command => command.x >= 40 - 1e-6 && command.x < 140))
})

test('custom edits replace only the selected ordinary portions, leaving first/even pages and sibling media intact', () => {
  const { workbook, settings, header } = nativeHeaderSample(), original = structuredClone(header)
  settings.render.headerFooterSetting.bottomCenter = 'Sheet @SheetPage / @TotalSheetPage'
  const resolve = () => {
    const parsed = sheetPrintNativeHeader(workbook, 's', settings, true)
    return nativePrintHeaderResources(parsed.header, parsed.native, parsed.edited)
  }
  const prepared = resolve(), commands = page => nativePrintHeaderCommands(context(settings), prepared, page, () => ({}))
  assert.equal(commands(0).find(command => command.kind === 'text').text, 'First')
  assert.equal(commands(1).find(command => command.kind === 'text').text, 'Even')
  assert.ok(commands(2).some(command => command.text === 'Sheet 7 / 3'))
  assert.ok(commands(2).some(command => command.kind === 'image'))
  assert.ok(!commands(2).some(command => command.text === '9'))
  settings.render.headerFooterSetting.topLeft = 'Logo replaced'
  assert.equal(resolve().images.has('LH'), false)
  settings.render.headerFooterSetting.topLeft = ''
  assert.equal(resolve().images.has('LH'), true)
  assert.deepEqual(header, original)
  settings.render.isCustomHeaderFooter = false
  assert.equal(sheetPrintNativeHeader(workbook, 's', settings, true), undefined)
})

test('native header rejects coerced run tags, sparse crops and missing source data', () => {
  for (const overrides of [{ kind: ['text'] }, { underline: null }, { underline: '2' }, { underline: true }]) {
    const { header, native } = nativeHeaderSample()
    Object.assign(header.sections.oddHeader[1][0], overrides)
    assert.equal(readNativePrintHeader(header, native), undefined)
  }
  const { header, native } = nativeHeaderSample()
  delete header.pictures.LH.crop[0]
  assert.equal(readNativePrintHeader(header, native), undefined)
})
test('native header overflow keeps combining marks and emoji sequences on the same line', () => {
  const { header, native, settings } = nativeHeaderSample(), ctx = context(settings)
  const graphemes = ['e\u0301', '👩‍💻']
  ctx.page.size.w = 101
  header.sections.firstHeader = [[{ ...header.sections.oddHeader[1][0], text: graphemes.join('\r') }], [], []]
  header.sections.firstFooter = [[], [], []]
  const text = nativePrintHeaderCommands(ctx, nativePrintHeaderResources(header, native), 0, () => ({})).filter(c => c.kind === 'text')
  assert.deepEqual(text.map(c => c.text), graphemes)
  assert.ok(text[1].y > text[0].y)
})
