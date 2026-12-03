import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { planSheetPrint } from '../src/features/sheet-print/sheet-print-layout.ts'
import { createSheetPrintSettings } from '../src/features/sheet-print/sheet-print-model.ts'
import { createSheetPrintPageScene } from '../src/features/sheet-print/sheet-print-scene.ts'
import { createSheetPrintCheckboxReader } from '../src/features/sheet-print/sheet-print-checkbox.ts'
import { sheetPrintGridCommands } from '../src/features/sheet-print/sheet-print-grid.ts'
async function setup(patch = {}) {
  const workbook = createBlankWorkbook(); workbook.id = 'print-scene'; const sheet = workbook.sheets[0]; sheet.id = workbook.activeSheetId = 's'; sheet.defaultRowHeight = 20; sheet.defaultColumnWidth = 40
  sheet.cells['0:0'] = createCell(0, 0, 'Keep'); sheet.cells['1:0'] = createCell(1, 0, 'Protected')
  const settings = createSheetPrintSettings(); settings.layout.pageSizeCustom = { w: 200, h: 200 }; settings.layout.margin = 'None'; settings.layout.freeze = []
  const plan = await planSheetPrint(workbook, settings), resources = { workbook, plan, now: new Date(2026, 10, 29), imageSource: () => undefined, watermark: () => undefined, ...patch }
  return { workbook, sheet, plan, resources }
}
test('paper scenes contain cell content with no editor selection, fill handle or original row/column headers', async () => {
  const { resources, plan } = await setup(), product = createSheetPrintPageScene(resources, plan.pages[0]), text = product.scene.commands.filter(command => command.kind === 'text').map(command => command.text)
  assert.ok(text.includes('Keep')); assert.equal(text.includes('A'), false); assert.equal(text.includes('1'), false)
  assert.equal(product.scene.commands.some(command => command.stroke === '#246bfd' && command.strokeWidth === 2), false); product.dispose()
})
test('permission-masked cells never enter printable text commands', async () => {
  const { resources, plan } = await setup({ canViewCell: (_sheet, row) => row !== 1 }), product = createSheetPrintPageScene(resources, plan.pages[0])
  assert.ok(product.scene.commands.some(command => command.kind === 'text' && command.text === 'Keep'))
  assert.equal(product.scene.commands.some(command => command.kind === 'text' && command.text === 'Protected'), false); product.dispose()
})
test('each projected content command is clipped to its actual fragment on paper', async () => {
  const { resources, plan } = await setup(), page = plan.pages[0], fragment = page.fragments[0], product = createSheetPrintPageScene(resources, page)
  const content = product.scene.commands.filter(command => command.kind === 'text' && ['Keep', 'Protected'].includes(command.text))
  assert.ok(content.length); for (const command of content) { assert.ok(command.clip.x >= fragment.rect.x); assert.ok(command.clip.y >= fragment.rect.y); assert.ok(command.clip.x + command.clip.width <= fragment.rect.x + fragment.rect.width + 1e-6) }
  product.dispose()
})
test('static checkbox output suppresses scalar text and uses the shared rule/value semantics', async () => {
  const { workbook, sheet, resources, plan } = await setup(); sheet.cells['0:0'] = createCell(0, 0, 1)
  sheet.dataValidations = [{ id: 'check', type: 'checkbox', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  const reader = createSheetPrintCheckboxReader(workbook, () => true); assert.deepEqual(reader('s', 0, 0), { checked: true })
  const next = await planSheetPrint(workbook, plan.settings), product = createSheetPrintPageScene({ ...resources, plan: next, checkboxState: reader }, next.pages[0])
  assert.equal(product.scene.commands.some(command => command.kind === 'text' && command.text === '1'), false)
  assert.ok(product.scene.commands.some(command => command.kind === 'line' && command.color === '#ffffff')); product.dispose()
})
test('cross-sheet checkbox formula permissions propagate instead of rendering a false unchecked state', async () => {
  const { workbook, sheet } = await setup(); sheet.cells['0:0'] = createCell(0, 0, 1)
  sheet.dataValidations = [{ id: 'check', type: 'checkbox', formula1: '=A2', formula2: '0', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] }]
  const reader = createSheetPrintCheckboxReader(workbook, () => { throw new Error('DENIED_SOURCE') })
  assert.throws(() => reader('s', 0, 0), /DENIED_SOURCE/)
})
test('page-grid decoration clips through the editor viewport and stays outside author settings', async () => {
  const { plan } = await setup(), sheet = plan.sheets.get('s'), before = JSON.stringify(plan.settings), commands = sheetPrintGridCommands(sheet.geometry,
    { width: 180, height: 100, scrollLeft: 10, scrollTop: 0, zoom: 1 }, plan.pages, '#123456')
  assert.ok(commands.length); assert.ok(commands.every(command => command.clip.width <= 180 && command.clip.height <= 100))
  const horizontal = commands.filter(command => command.kind === 'line' && command.y1 === command.y2)
  assert.ok(horizontal.length && horizontal.every(command => command.pixelSnap))
  const origin = sheet.geometry.headerWidth - 10 + plan.pages[0].fragments[0].sourceX
  for (const command of horizontal.filter(command => command.x1 > command.clip.x)) assert.equal((command.x1 - origin) % 10, 0)
  assert.equal(JSON.stringify(plan.settings), before)
})
