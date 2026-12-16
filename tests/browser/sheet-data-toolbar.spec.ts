import { evaluateWorkbench } from './helpers/workbench-runtime'
import { chooseAntSelect } from '../../packages/office-studio/tests/ant-select-browser-helpers.js'
import { expect, test, type Locator, type Page } from '@playwright/test'
import type { WorkbookModel } from '../../packages/office-studio/src/domain/model'
type Runtime = typeof import('../../examples/workbench/src/runtime')
type ViewAdapter = typeof import('../../packages/office-studio/src/services/excelViewAdapter')
type GridLayout = typeof import('../../packages/office-studio/src/rendering/spreadsheet/layout')

test('cross-workbook Paste Link commits the native catalog with the cell and restores both on undo and redo', async ({ page }) => {
  await seed(page)
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const source = officeAPI.createWorkbook({ id: 'paste-link-source', name: 'Link source.xlsx' })
    const sourceSheet = source.getActiveSheet()!; sourceSheet.getRange('A1:B1').setValues([[47, 'linked text']])
    await sourceSheet.getRange('A1:B1').copyAsync()
    const target = officeAPI.createWorkbook({ id: 'paste-link-target', name: 'Link target.xlsx' })
    const result = await target.getActiveSheet()!.getRange('D4').pasteLinkAsync()
    await target.waitForCalculation()
    return { result, sheetName: sourceSheet.getSheetName() }
  })
  expect(result.result.accepted).toBe(true)
  const after = await snapshot(page)
  expect(after.sheets[0]!.cells['3:3']?.formula).toBe(`='[1]${result.sheetName}'!$A$1`)
  expect(after.sheets[0]!.cells['3:3']?.value).toBe(47)
  expect(after.sheets[0]!.cells['3:4']?.value).toBe('linked text')
  expect(after.externalLinks?.links[0]?.relationships[0]?.target).toBe('Link%20source.xlsx')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).externalLinks).toBeUndefined()
  expect((await snapshot(page)).sheets[0]!.cells['3:3']?.formula).toBeUndefined()
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await calculationSettled(page)
  expect((await snapshot(page)).externalLinks).toEqual(after.externalLinks)
  expect((await snapshot(page)).sheets[0]!.cells['3:3']?.value).toBe(47)
})

test('startup never fetches an authored target, asks once, and honors a persisted never-refresh preference', async ({ page }) => {
  await seed(page)
  let remoteCalls = 0
  await page.route('https://example.invalid/**', route => { remoteCalls++; return route.abort() })
  const create = async (updateMode: 'always' | 'never') => evaluateWorkbench(page, ({ officeAPI }, mode) => {
    const relationshipId = 'rIdBook'
    officeAPI.createWorkbook({ id: `external-${mode}`, name: `External ${mode}`, externalLinks: { updateMode: mode, links: [{ relationshipId,
      relationships: [{ id: relationshipId, kind: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath', target: 'https://example.invalid/trusted.xlsx' }],
      sheetNames: ['Data'], definedNames: [], sheets: [{ sheetId: 0, cells: [{ row: 0, col: 0, kind: 'n', value: '49' }] }] }] } })
  }, updateMode)
  await create('always')
  const dialog = page.getByRole('dialog', { name: '工作簿外部链接', exact: true })
  await expect(dialog).toBeVisible()
  await expect(dialog.getByText('此工作簿包含其他文件的链接。')).toBeVisible()
  await dialog.getByRole('button', { name: '保持现有值' }).click()
  await expect(dialog).toBeHidden()
  await create('never')
  await expect.poll(async () => (await snapshot(page)).name).toBe('External never')
  await expect(dialog).toBeHidden()
  expect(remoteCalls).toBe(0)
})

test('fixed array shortcut commits its whole rectangle in one history entry', async ({ page }) => {
  await seed(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('K16:L17'); await name.press('Enter')
  const editor = page.getByRole('textbox', { name: '公式编辑', exact: true })
  const undo = (await historyState(page)).undo
  await editor.click(); await editor.fill('=SEQUENCE(2,2,7)'); await editor.press('Control+Shift+Enter')
  await calculationSettled(page)
  const after = (await snapshot(page)).sheets[0]!
  expect(after.cells['15:10']?.metadata?.nativeFormula).toMatchObject({ type: 'array', fixed: { rows: 2, columns: 2 } })
  expect(after.cells['16:11']?.value).toBe(10)
  expect((await historyState(page)).undo).toBe(undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).sheets[0]!.cells['15:10']?.formula).toBeFalsy()
  expect((await snapshot(page)).sheets[0]!.cells['16:11']?.value).toBeFalsy()
})

test('all six data dialogs exclude competing API openings in either direction and preserve history', async ({ page }) => {
  await seed(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1'); await name.press('Enter')
  const commands = [
    ['sheet.operation.open-text-import', '从文本/CSV 导入', '取消'],
    ['sheet.operation.open-xml-import', '从 XML 导入', '取消'],
    ['sheet.operation.open-text-to-columns', '文本分列', '取消'],
    ['sheet.operation.open-remove-duplicates', '删除重复项', '取消'],
    ['sheet.operation.open-goal-seek', '单变量求解', '取消'],
    ['sheet.operation.open-solver', '规划求解', '放弃参数'],
  ] as const
  const before = await snapshot(page), depth = (await historyState(page)).undo
  for (const [command, title, cancel] of commands) {
    expect(await evaluateWorkbench(page, ({ officeAPI }, command) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!
      if (command === 'sheet.operation.open-text-import') return sheet.getRange('A1').openTextImportDialog({ text: 'a;b', delimiter: 4, detectNumbers: false })
      return officeAPI.executeCommandSync(command, { unitId: book.getId(), sheetId: sheet.getSheetId(), range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } })
    }, command)).toBe(true)
    const dialog = page.getByRole('dialog', { name: title, exact: true })
    await expect(dialog).toBeVisible()
    if (command === 'sheet.operation.open-text-import') {
      await expect(dialog.getByRole('textbox', { name: '文本数据', exact: true })).toHaveValue('a;b')
      await expect(dialog.getByRole('checkbox', { name: '自动识别分隔符', exact: true })).not.toBeChecked()
      await expect(dialog.getByRole('checkbox', { name: '分号', exact: true })).toBeChecked()
      await expect(dialog.getByRole('checkbox', { name: '识别数字', exact: true })).not.toBeChecked()
    }
    const competing = await evaluateWorkbench(page, ({ officeAPI }, ids) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!
      return ids.map(id => officeAPI.executeCommandSync(id, { unitId: book.getId(), sheetId: sheet.getSheetId(), range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } }))
    }, commands.filter(([id]) => id !== command).map(([id]) => id))
    expect(competing).toEqual(commands.filter(([id]) => id !== command).map(() => false))
    await expect(dialog).toBeVisible()
    await dialog.getByRole('button', { name: cancel, exact: true }).click()
    await expect(dialog).toBeHidden()
  }
  expect((await historyState(page)).undo).toBe(depth)
  expect((await snapshot(page)).sheets).toEqual(before.sheets)
})

test('text import previews quoted file records then commits one undoable rectangle', async ({ page }) => {
  await seed(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), ribbon = page.getByTestId('workbench-ribbon')
  await name.fill('J12'); await name.press('Enter'); await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '从文本/CSV 导入', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '从文本/CSV 导入', exact: true }), before = await snapshot(page), depth = (await historyState(page)).undo
  await dialog.locator('input[type=file]').setInputFiles({ name: 'quoted.csv', mimeType: 'text/csv', buffer: Buffer.from('sep=;\r\n"北\r\n京";"1.234,5"\r\n"=1+1";"x""y"\r\n') })
  await dialog.getByRole('textbox', { name: '小数分隔符', exact: true }).fill(',')
  await dialog.getByRole('textbox', { name: '千位分隔符（可留空）', exact: true }).fill('.')
  await dialog.getByRole('button', { name: '读取并预览', exact: true }).click()
  await expect(dialog.getByRole('button', { name: '导入', exact: true })).toBeEnabled()
  expect((await historyState(page)).undo).toBe(depth); expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  await dialog.getByRole('button', { name: '导入', exact: true }).click(); await expect(dialog).toBeHidden()
  const after = await snapshot(page)
  expect(after.sheets[0]!.cells['11:9']?.value).toBe('北\r\n京'); expect(after.sheets[0]!.cells['11:10']?.value).toBe(1234.5)
  expect(after.sheets[0]!.cells['12:9']?.value).toBe('=1+1'); expect(after.sheets[0]!.cells['12:9']?.formula).toBeNull()
  expect(after.sheets[0]!.cells['12:10']?.value).toBe('x"y'); expect((await historyState(page)).undo).toBe(depth + 1)
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
})

test('XML import previews repeated nodes and creates a populated worksheet with one undo', async ({ page }) => {
  await seed(page)
  const before = await snapshot(page), depth = (await historyState(page)).undo, ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '从 XML 导入', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '从 XML 导入', exact: true })
  await dialog.locator('input[type=file]').setInputFiles({ name: 'records.xml', mimeType: 'application/xml',
    buffer: Buffer.from('<data><item><name>North</name><amount>42</amount></item><item><name>=1+1</name><amount>7</amount></item></data>') })
  await option(page, dialog.getByRole('combobox', { name: '导入目标', exact: true }), '新工作表')
  await dialog.getByRole('textbox', { name: 'XML 新工作表名称', exact: true }).fill('XML Data')
  await dialog.getByRole('button', { name: '读取并预览', exact: true }).click()
  await expect(dialog.getByRole('button', { name: '导入', exact: true })).toBeEnabled()
  expect((await snapshot(page)).sheets.length).toBe(before.sheets.length); expect((await historyState(page)).undo).toBe(depth)
  await dialog.getByRole('button', { name: '导入', exact: true }).click(); await expect(dialog).toBeHidden()
  const after = await snapshot(page), sheet = after.sheets.find(sheet => sheet.name === 'XML Data')!
  expect(sheet.cells['0:0']?.value).toBe('name'); expect(sheet.cells['1:1']?.value).toBe(42)
  expect(sheet.cells['2:0']?.value).toBe('=1+1'); expect(sheet.cells['2:0']?.formula).toBeNull()
  expect(after.activeSheetId).toBe(sheet.id); expect((await historyState(page)).undo).toBe(depth + 1)
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).sheets).toEqual(before.sheets)
})

test('ordinary XML date order is explicit and the selected order survives the preview-to-commit boundary', async ({ page }) => {
  await seed(page)
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '从 XML 导入', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '从 XML 导入', exact: true })
  await option(page, dialog.getByRole('combobox', { name: '导入目标', exact: true }), '新工作表')
  await option(page, dialog.getByRole('combobox', { name: '日期识别', exact: true }), '日 / 月 / 年')
  await dialog.locator('input[type=file]').setInputFiles({ name: 'regional.xml', mimeType: 'application/xml',
    buffer: Buffer.from('<data><item><date>01.02.2024</date></item><item><date>29.02.2023</date></item></data>') })
  await dialog.getByRole('button', { name: '读取并预览', exact: true }).click()
  await expect(dialog.getByRole('button', { name: '导入', exact: true })).toBeEnabled()
  await dialog.getByRole('button', { name: '导入', exact: true }).click()
  await expect(dialog).toBeHidden()
  const book = await snapshot(page), sheet = book.sheets.find(sheet => sheet.id === book.activeSheetId)!
  expect(sheet.cells['1:0']?.value).toBe((Date.UTC(2024, 1, 1) - Date.UTC(1899, 11, 30)) / 86400000)
  expect(sheet.cells['1:0']?.style.numberFormat).toBe('dd.mm.yyyy')
  expect(sheet.cells['2:0']?.value).toBe('29.02.2023')
})

test('XML facade applies at an existing origin and retains values across public save/reopen', async ({ page }) => {
  await seed(page)
  const result = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!, range = sheet.getRange('J10')
    const xml = '<data><value>true</value><number>12.5</number></data>', preview = await range.previewXmlImport(xml)
    const imported = await range.importXml(xml), saved = book.save()
    officeAPI.createWorkbook({ ...saved, id: 'xml-public-reopen' })
    const reopened = officeAPI.getActiveWorkbook()!.save()
    return { preview, imported, reopened }
  })
  expect(result.preview).toMatchObject({ rowCount: 2, columnCount: 2, overwriteCount: 0 })
  expect(result.imported).toMatchObject({ changed: true, range: { startRow: 9, endRow: 10, startCol: 9, endCol: 10 } })
  expect(result.reopened.sheets[0]!.cells['10:9']?.value).toBe(true); expect(result.reopened.sheets[0]!.cells['10:10']?.value).toBe(12.5)
})

test('data validation extends a partial selection only on Apply and updates matching rules in one edit', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('A1:A2').setDataValidation({ type: 'whole', operator: 'between', formula1: '1', formula2: '10' })
    sheet.getRange('A8:A9').setDataValidation({ type: 'whole', operator: 'between', formula1: '1', formula2: '10' })
  })
  const before = await snapshot(page), depth = (await historyState(page)).undo
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), ribbon = page.getByTestId('workbench-ribbon')
  await name.fill('A1:A4'); await name.press('Enter'); await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '数据验证', exact: true }).first().click()
  await page.getByRole('menuitem', { name: '管理验证规则', exact: true }).click()
  const panel = page.locator('.validation-sidebar')
  await panel.getByRole('button', { name: '编辑选区', exact: true }).click()
  await panel.getByRole('button', { name: '扩展现有设置', exact: true }).click()
  expect((await snapshot(page)).sheets[0]!.dataValidations).toEqual(before.sheets[0]!.dataValidations)
  expect((await historyState(page)).undo).toBe(depth)
  await panel.getByRole('checkbox', { name: '将更改应用到所有相同设置的单元格', exact: true }).check()
  await panel.getByRole('button', { name: '应用', exact: true }).click()
  await expect.poll(async () => (await historyState(page)).undo).toBe(depth + 1)
  const rules = (await snapshot(page)).sheets[0]!.dataValidations!
  expect(rules).toHaveLength(1)
  expect(rules[0]!.ranges.some(range => range.startRow === 0 && range.endRow === 3)).toBe(true)
  expect(rules[0]!.ranges.some(range => range.startRow === 7 && range.endRow === 8)).toBe(true)
  await panel.getByRole('button', { name: '关闭', exact: true }).click()
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).sheets[0]!.dataValidations).toEqual(before.sheets[0]!.dataValidations)
})

// Solver draft: needs the matching production WASM; do not run during implementation.
test('Solver uses Ant constraint fields and accepts a reversible multivariable result', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const workbook = officeAPI.getActiveWorkbook()!
    workbook.setCalculationMode('manual')
    workbook.getActiveSheet()!.getRange('A1:E1').setValues([[1, 1, { f: '=A1+B1', v: 2 }, { f: '=E1+1', v: 13 }, { f: '=3*A1+2*B1+7', v: 12 }]])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), ribbon = page.getByTestId('workbench-ribbon')
  await name.fill('E1'); await name.press('Enter'); await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '规划求解', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '规划求解', exact: true })
  await dialog.getByRole('button', { name: '选取', exact: true }).nth(1).click()
  await expect(dialog).toBeHidden(); await name.fill('A1:B1'); await name.press('Enter')
  await page.getByRole('button', { name: '使用当前选区', exact: true }).click()
  await expect(dialog.getByRole('textbox', { name: '可变单元格区域', exact: true })).toHaveValue(/!A1:B1$/)
  for (const [index, [left, right]] of [['C1','4'], ['A1','2'], ['B1','3']].entries()) {
    await dialog.getByRole('button', { name: '添加约束', exact: true }).click()
    await dialog.getByRole('textbox', { name: `约束 ${index + 1} 左侧`, exact: true }).fill(left!)
    await dialog.getByRole('textbox', { name: `约束 ${index + 1} 右侧`, exact: true }).fill(right!)
  }
  const depth = (await historyState(page)).undo
  await dialog.getByRole('button', { name: '求解', exact: true }).click()
  await expect(dialog.getByRole('button', { name: '保留求解结果', exact: true })).toBeEnabled()
  expect((await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(1); expect((await historyState(page)).undo).toBe(depth)
  await dialog.getByRole('button', { name: '保留求解结果', exact: true }).click(); await expect(dialog).toBeHidden()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:3']?.value).toBe(18)
  expect((await historyState(page)).undo).toBe(depth + 1)
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(1)
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click(); expect((await snapshot(page)).sheets[0]!.cells['0:4']?.value).toBe(17)
})

// Goal-seek draft: run only in the unified validation phase with fresh WASM.
test('goal seek uses the Ant range picker and accepts one reversible edit while cancel preserves author cells', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!
    book.setCalculationMode('manual')
    book.getActiveSheet()!.getRange('A1:C1').setValues([[1, { f: '=A1*2', v: 2 }, { f: '=B1+1', v: 3 }]])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), ribbon = page.getByTestId('workbench-ribbon')
  await name.fill('B1'); await name.press('Enter')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '单变量求解', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '单变量求解', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('spinbutton', { name: '目标值', exact: true }).fill('10')
  await dialog.getByRole('button', { name: '选取', exact: true }).nth(1).click()
  await expect(dialog).toBeHidden()
  await name.fill('A1'); await name.press('Enter')
  await page.getByRole('button', { name: '使用当前选区', exact: true }).click()
  await expect(dialog).toBeVisible()
  await expect(dialog.getByRole('textbox', { name: '可变单元格', exact: true })).toHaveValue(/!A1$/)
  const before = await snapshot(page), depth = (await historyState(page)).undo
  await dialog.getByRole('button', { name: '开始求解', exact: true }).click()
  await expect(dialog.getByRole('button', { name: '接受结果', exact: true })).toBeEnabled()
  expect((await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(1)
  expect((await historyState(page)).undo).toBe(depth)
  await dialog.getByRole('button', { name: '接受结果', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(async () => Number((await snapshot(page)).sheets[0]!.cells['0:2']?.value)).toBeCloseTo(11, 3)
  expect((await historyState(page)).undo).toBe(depth + 1)
  await name.fill('B1'); await name.press('Enter')
  await ribbon.getByRole('button', { name: '单变量求解', exact: true }).click()
  await dialog.getByRole('spinbutton', { name: '目标值', exact: true }).fill('12')
  await dialog.getByRole('textbox', { name: '可变单元格', exact: true }).fill('A1')
  await dialog.getByRole('button', { name: '开始求解', exact: true }).click()
  await expect(dialog.getByRole('button', { name: '接受结果', exact: true })).toBeEnabled()
  await dialog.getByRole('button', { name: '取消', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect((await historyState(page)).undo).toBe(depth + 1)
  expect(Number((await snapshot(page)).sheets[0]!.cells['0:0']?.value)).toBeCloseTo(5, 3)
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(before.sheets[0]!.cells['0:0']?.value)
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => Number((await snapshot(page)).sheets[0]!.cells['0:0']?.value)).toBeCloseTo(5, 3)
})

test('text wizard previews qualified numeric fields and confirms overwrite before one reversible edit', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('A1:B2').setValues([['"1.234,5";0', 'old'], ['"north;west";east', null]])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1:A2'); await name.press('Enter')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '文本分列', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '文本分列', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('checkbox', { name: '逗号', exact: true }).uncheck()
  await dialog.getByRole('checkbox', { name: '分号', exact: true }).check()
  await dialog.getByRole('textbox', { name: '小数分隔符', exact: true }).fill(',')
  await dialog.getByRole('textbox', { name: '千位分隔符', exact: true }).fill('.')
  await expect(dialog.getByRole('cell', { name: '1234.5', exact: true })).toBeVisible()
  await expect(dialog.getByRole('cell', { name: 'north;west', exact: true })).toBeVisible()
  const before = await snapshot(page), depth = (await historyState(page)).undo
  await dialog.getByRole('button', { name: '完成分列', exact: true }).click()
  await expect(dialog.getByRole('checkbox', { name: '确认覆盖这些单元格', exact: true })).toBeVisible()
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  expect((await historyState(page)).undo).toBe(depth)
  await dialog.getByRole('checkbox', { name: '确认覆盖这些单元格', exact: true }).check()
  await dialog.getByRole('button', { name: '完成分列', exact: true }).click()
  await expect(dialog).not.toBeVisible()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(1234.5)
  const result = await snapshot(page)
  expect(result.sheets[0]!.cells['0:1']?.value).toBe(0)
  expect(result.sheets[0]!.cells['1:0']?.value).toBe('north;west')
  expect((await historyState(page)).undo).toBe(depth + 1)
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe('"1.234,5";0')
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(1234.5)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = officeAPI.getActiveWorkbook()!.save()
    officeAPI.createWorkbook({ ...JSON.parse(JSON.stringify(saved)), id: 'text-wizard-reopened' })
  })
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(1234.5)
})

test('large text wizard cancels an active request without publishing partial cells', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('A1').setValue(`${'x'.repeat(2_000_000)},end`)
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1'); await name.press('Enter')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '文本分列', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '文本分列', exact: true }), depth = (await historyState(page)).undo
  await dialog.getByRole('button', { name: '完成分列', exact: true }).click()
  const cancel = dialog.getByRole('button', { name: '取消处理', exact: true })
  await expect(cancel).toBeEnabled(); await cancel.click()
  await expect(dialog).not.toBeVisible()
  expect((await historyState(page)).undo).toBe(depth)
  expect((await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe(`${'x'.repeat(2_000_000)},end`)
})

test('remove duplicates selects keys, preserves outside cells and supports undo/redo and snapshot reopen', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('A1:C4').setValues([
      ['Key', 'Value', 'Outside'], ['north', 1, 'x'], ['north', 2, 'y'], ['south', 3, 'z'],
    ])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1:B4'); await name.press('Enter')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '删除重复项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '删除重复项', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('radio', { name: '保持当前选区', exact: true }).check()
  await dialog.getByRole('checkbox', { name: '数据包含标题行', exact: true }).check()
  await dialog.getByRole('checkbox', { name: 'B · Value', exact: true }).uncheck()
  const depth = (await historyState(page)).undo
  await dialog.getByRole('button', { name: '确定', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['2:0']?.value).toBe('south')
  expect((await snapshot(page)).sheets[0]!.cells['3:2']?.value).toBe('z')
  expect((await snapshot(page)).sheets[0]!.cells['3:0']?.value ?? null).toBeNull()
  expect((await historyState(page)).undo).toBe(depth + 1)
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['2:0']?.value).toBe('north')
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['2:0']?.value).toBe('south')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.createWorkbook({ ...officeAPI.getActiveWorkbook()!.save(), id: 'dedup-browser-reopened' })
  })
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['2:0']?.value).toBe('south')
})

test('remove duplicates cancellation leaves the workbook unchanged', async ({ page }) => {
  await seed(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1:B4'); await name.press('Enter')
  const before = await snapshot(page), depth = (await historyState(page)).undo
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.getByRole('button', { name: '删除重复项', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '删除重复项', exact: true })
  await dialog.getByRole('button', { name: '取消', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect((await snapshot(page)).sheets).toEqual(before.sheets)
  expect((await historyState(page)).undo).toBe(depth)
})

async function snapshot(page: Page): Promise<WorkbookModel> {
  return evaluateWorkbench(page, ({ studio }) => {
    return JSON.parse(JSON.stringify(studio.getWorkbookModel(studio.activeWorkbookId))) as WorkbookModel
  })
}
async function historyState(page: Page): Promise<{ revision: number; undo: number; redo: number }> {
  return evaluateWorkbench(page, ({ studio }) => {
    const history = studio.editor.history.units[studio.activeWorkbookId]
    if (!history) throw new Error('Active worksheet history is missing')
    return { revision: history.revision, undo: history.undo.length, redo: history.redo.length }
  })
}
async function calculationSettled(page: Page): Promise<void> {
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    await officeAPI.getActiveWorkbook()!.waitForCalculation()
  })
}
async function visibleCellPoint(page: Page, row: number, column: number): Promise<{ x: number; y: number; hiddenHeights: number[] }> {
  return page.evaluate(async ({ row, column }) => {
    const resources = performance.getEntriesByType('resource')
    const loadedPath = (suffix: string): string => {
      const path = resources.filter(entry => new URL(entry.name).pathname.replace(/\.ts$/, '').endsWith(suffix.replace(/\.ts$/, ''))).at(-1)?.name
      if (!path) throw new Error(`Expected a loaded editor module: ${suffix}`)
      return path
    }
    const { studio } = await import(loadedPath('/src/runtime.ts')) as Runtime
    const { toExcelWorkbookView } = await import(loadedPath('/services/excelViewAdapter.ts')) as ViewAdapter
    const { SpreadsheetGeometry } = await import(loadedPath('/rendering/spreadsheet/layout.ts')) as GridLayout
    const workbook = studio.getWorkbookModel(studio.activeWorkbookId)
    if (!workbook) throw new Error('Active workbook is missing')
    const view = toExcelWorkbookView(workbook), sheet = view.sheets.find(sheet => sheet.id === view.activeSheetId)
    const scroll = document.querySelector<HTMLElement>('.excel-workbench .canvas-scroll')
    if (!sheet || !scroll) throw new Error('Active Canvas viewport is missing')
    const geometry = new SpreadsheetGeometry(sheet)
    const rect = geometry.cellRect(row, column, { width: scroll.clientWidth, height: scroll.clientHeight, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1 })
    return { x: rect.x + rect.width / 2, y: rect.y + rect.height / 2, hiddenHeights: [geometry.rows.size(2), geometry.rows.size(4)] }
  }, { row, column })
}
async function seed(page: Page): Promise<void> {
  await page.addInitScript(() => performance.setResourceTimingBufferSize(10000))
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.createWorkbook({ id: 'toolbar-data', name: '筛选与排序' })
    book.getActiveSheet()!.getRange('A1:C5').setValues([['地区', '销售', '货号'], ['东', 10, 'a'], ['西', 20, 'b'], ['东', 30, 'c'], ['西', 40, 'd']])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('A1:C5'); await name.press('Enter')
}
async function open(page: Page, name: '筛选' | '自定义排序', choice: 'keep' | 'extend' = 'keep'): Promise<Locator> {
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  if (name === '筛选') {
    const filter = ribbon.locator('[data-ribbon-item="sheet.data.filter"]')
    if (!(await snapshot(page)).sheets[0]!.autoFilter) await filter.getByRole('button', { name: /^筛\s*选$/ }).click()
    await filter.getByRole('button', { name: '筛选选项', exact: true }).click()
    await page.getByRole('menuitem', { name: '筛选条件', exact: true }).click()
  }
  if (name === '自定义排序') {
    await ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button', { name: '排序和筛选', exact: true }).click()
    await page.getByRole('menuitem', { name, exact: true }).click()
    const reminder = page.getByRole('dialog', { name: '排序区域', exact: true })
    await expect(reminder).toBeVisible()
    await reminder.getByRole('radio', { name: choice === 'extend' ? '扩展选定区域' : '保持当前选区', exact: true }).check()
    await reminder.getByRole('button', { name: '确认区域', exact: true }).click()
  }
  const panel = page.getByRole('dialog', { name: '排序与筛选', exact: true })
  await expect(panel).toBeVisible()
  return panel
}
async function option(page: Page, control: Locator, label: string): Promise<void> {
  await control.click()
  const id = await control.getAttribute('aria-controls')
  if (!id) throw new Error('The select does not identify its option list')
  const popup = page.locator('.ant-select-dropdown').filter({ has: page.locator(`[id="${id}"]`) })
  await popup.locator('.ant-select-item-option-content').getByText(label, { exact: true }).click()
}

for (const choice of ['keep', 'extend'] as const) test(`the quick sort menu uses its explicit ${choice} region and records one history`, async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('A1:C5').clearContent(); sheet.getRange('A1:B3').setValues([['row-c', 'c'], ['row-a', 'a'], ['row-b', 'b']])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('B1:B3'); await name.press('Enter')
  const before = await snapshot(page), history = await historyState(page), ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button', { name: '排序和筛选', exact: true }).click()
  await page.getByRole('menuitem', { name: choice === 'keep' ? '升序' : '扩展选定区域升序', exact: true }).click()
  await expect(page.getByRole('dialog', { name: '排序区域', exact: true })).toBeHidden()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:1']?.value).toBe('a')
  const sorted = await snapshot(page)
  expect([0, 1, 2].map(row => sorted.sheets[0]!.cells[`${row}:0`]?.value)).toEqual(choice === 'keep' ? ['row-c', 'row-a', 'row-b'] : ['row-a', 'row-b', 'row-c'])
  await expect(name).toHaveValue(choice === 'keep' ? 'B1:B3' : 'A1:B3')
  expect((await historyState(page)).undo).toBe(history.undo + 1)
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:1']?.value).toBe('a')
})

test('quick sort from one cell changes records only when expansion is selected', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('A1:C5').clearContent(); sheet.getRange('A1:B3').setValues([['row-c', 'c'], ['row-a', 'a'], ['row-b', 'b']])
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('B2'); await name.press('Enter')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  const sort = ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button', { name: '排序和筛选', exact: true })
  const before = await snapshot(page), history = await historyState(page)
  await sort.click()
  const ascending = page.getByRole('menuitem', { name: '升序', exact: true })
  await expect(ascending).toBeEnabled(); await ascending.click()
  await expect(page.getByRole('dialog', { name: '排序区域', exact: true })).toBeHidden()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(history)
  await expect(name).toHaveValue('B2')
  await sort.click()
  await page.getByRole('menuitem', { name: '扩展选定区域升序', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe('row-a')
  await expect(page.getByRole('dialog', { name: '排序区域', exact: true })).not.toBeVisible()
})

test('the canvas sort submenu operates on the current selection and observes its command lock', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('A1:C5').clearContent()
    sheet.getRange('A1:B3').setValues([['row-a', 'a'], ['row-c', 'c'], ['row-b', 'b']])
    const lock = studio.acquireCommandLock(['sheet.command.sort-descending'], { id: 'canvas-sort', message: 'Locked' }, { unitId: studio.activeWorkbookId })
    Object.assign(window, { unlockCanvasSort: () => lock.dispose() })
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('B1:B3'); await name.press('Enter')
  const before = await snapshot(page), history = await historyState(page)
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const point = await visibleCellPoint(page, 1, 1)
  await grid.click({ button: 'right', position: { x: point.x, y: point.y } })
  const menu = page.getByRole('menu', { name: '单元格上下文菜单', exact: true })
  const sort = menu.getByRole('menuitem', { name: /^(排序|排序和筛选)$/ })
  await sort.hover()
  const ascending = page.getByRole('menuitem', { name: '升序', exact: true })
  const descending = page.getByRole('menuitem', { name: '降序', exact: true })
  await expect(descending).toHaveAttribute('aria-disabled', 'true')
  await expect(ascending).not.toHaveAttribute('aria-disabled', 'true')
  expect(await snapshot(page)).toEqual(before)
  expect(await historyState(page)).toEqual(history)
  await page.evaluate(() => (window as Window & { unlockCanvasSort(): void }).unlockCanvasSort())
  await expect(descending).not.toHaveAttribute('aria-disabled', 'true')
  await descending.click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['0:1']?.value).toBe('c')
  const sorted = await snapshot(page)
  expect([0, 1, 2].map(row => sorted.sheets[0]!.cells[`${row}:0`]?.value)).toEqual(['row-a', 'row-c', 'row-b'])
  await expect(name).toHaveValue('B1:B3')
  expect((await historyState(page)).undo).toBe(history.undo + 1)
})

test('the filter toolbar acts on its existing range while the unrelated selection is edit-protected', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!
    sheet.setAutoFilter('A1:C5').setFilterCriteria(0, { kind: 'values', selectedItems: ['东'] })
    const saved = book.save()
    saved.sheets[0]!.rangeProtectionRules = [{ id: 'unrelated', permissionId: 'unrelated', ownerUserId: 'owner', allowedUserIds: [],
      editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 8, endRow: 8, startCol: 9, endCol: 9 }] }]
    officeAPI.createWorkbook({ ...saved, id: 'toolbar-filter-independent-selection' })
  })
  const ribbon = page.getByTestId('workbench-ribbon'), name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('J9'); await name.press('Enter')
  await expect(name).toHaveValue('J9')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await expect(ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button')).toBeDisabled()
  const filter = ribbon.locator('[data-ribbon-item="sheet.data.filter"]')
  async function choose(label: string): Promise<void> {
    await filter.getByRole('button', { name: '筛选选项', exact: true }).click()
    const action = page.getByRole('menuitem', { name: label, exact: true })
    await expect(action).toBeEnabled()
    await action.click()
  }

  const before = await snapshot(page), history = await historyState(page)
  await choose('筛选条件')
  const panel = page.getByRole('dialog', { name: '排序与筛选', exact: true })
  await expect(panel.getByRole('textbox', { name: '排序筛选数据区域', exact: true })).toHaveValue('A1:C5')
  await panel.locator('.ant-modal-close').click()
  await expect(panel).toBeHidden()
  await choose('重新应用')
  expect((await snapshot(page)).sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
  expect(await historyState(page)).toEqual(history)

  await evaluateWorkbench(page, ({ studio }) => {
    const guard = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== 'sheet.command.clear-filter') return
      guard.dispose()
      ;(event.params as { sheetId: string }).sheetId = 'replacement-sheet'
    })
  })
  await choose('清除筛选')
  expect((await snapshot(page)).sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
  expect(await historyState(page)).toEqual(history)
  await choose('清除筛选')
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.columns).toEqual({})
  expect((await historyState(page)).undo).toBe(history.undo + 1)
  await filter.getByRole('button', { name: /^筛\s*选$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter).toBeUndefined()
  expect((await historyState(page)).undo).toBe(history.undo + 2)
  await expect(name).toHaveValue('J9')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  const undo = ribbon.getByRole('button', { name: /^撤\s*销$/ })
  await undo.click(); await undo.click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
})

test('toolbar value filtering, clearing, undo and snapshot reopening use the live worksheet', async ({ page }) => {
  const errors: string[] = []; page.on('pageerror', error => errors.push(error.message))
  await seed(page)
  const panel = await open(page, '筛选')
  await panel.getByRole('checkbox', { name: '西', exact: true }).uncheck()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([2, 4])
  await expect(panel.getByRole('checkbox', { name: '西', exact: true })).not.toBeChecked()
  await panel.locator('.ant-modal-close').click()
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const point = await visibleCellPoint(page, 3, 0)
  expect(point.hiddenHeights).toEqual([0, 0])
  // The third painted row is logical row 4 after West rows 3 and 5 collapse.
  // A model-only hidden list would still hit A3 here, making this assertion fail.
  await grid.click({ position: { x: point.x, y: point.y } })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await expect(name).toHaveValue('A4')
  await expect(grid.getByRole('gridcell')).toContainText('东')
  await grid.press('ArrowUp'); await expect(name).toHaveValue('A2')
  await grid.press('ArrowDown'); await expect(name).toHaveValue('A4')
  await grid.press('ArrowDown'); await expect(name).toHaveValue('A6')
  await open(page, '筛选')
  await expect(panel.getByRole('checkbox', { name: '西', exact: true })).not.toBeChecked()
  await panel.getByRole('button', { name: '全不选', exact: true }).click()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 2, 3, 4])
  await panel.getByRole('button', { name: '清除全部条件', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([])
  await panel.locator('.ant-modal-close').click()
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 2, 3, 4])
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const original = officeAPI.getActiveWorkbook()!, data = JSON.parse(JSON.stringify(original.save())) as WorkbookModel
    officeAPI.disposeUnit(original.getId()); officeAPI.createWorkbook(data)
  })
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 2, 3, 4])
  expect(errors).toEqual([])
})

test('filter heading controls open the clicked column and apply multiple colors through one history transaction', async ({ page }) => {
  const errors: string[] = []; page.on('pageerror', error => errors.push(error.message))
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('B2').setBackground('#ff0000'); sheet.getRange('B4').setBackground('#00ff00')
    sheet.setAutoFilter('A1:C5')
  })
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('C8'); await name.press('Enter')
  const columnButton = page.getByRole('button', { name: '筛选第 2 列', exact: true })
  await expect(columnButton).toBeVisible(); await columnButton.click()
  const panel = page.getByRole('dialog', { name: '排序与筛选', exact: true })
  await expect(panel.getByRole('combobox', { name: '筛选字段', exact: true })).toBeVisible()
  await option(page, panel.getByRole('combobox', { name: '筛选方式', exact: true }), '按颜色筛选')
  const before = await snapshot(page), history = await historyState(page)
  await panel.getByRole('checkbox', { name: '填充颜色 #ff0000', exact: true }).check()
  await panel.getByRole('checkbox', { name: '填充颜色 #00ff00', exact: true }).check()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(history)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([2, 4])
  expect((await snapshot(page)).sheets[0]!.autoFilter?.columns[1]?.kind).toBe('color')
  expect((await historyState(page)).undo).toBe(history.undo + 1)
  await panel.locator('.ant-modal-close').click()
  await expect(columnButton).toHaveAttribute('aria-pressed', 'true')
  await expect(name).toHaveValue('C8')
  await columnButton.click()
  await expect(panel.getByRole('checkbox', { name: '填充颜色 #ff0000', exact: true })).toBeChecked()
  await panel.getByRole('checkbox', { name: '文字颜色 #000000', exact: true }).check()
  await expect(panel.getByRole('checkbox', { name: '填充颜色 #ff0000', exact: true })).not.toBeChecked()
  await expect(panel.getByRole('checkbox', { name: '填充颜色 #00ff00', exact: true })).not.toBeChecked()
  await panel.getByRole('checkbox', { name: '文字颜色 #000000', exact: true }).uncheck()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.columns).toEqual({})
  expect(errors).toEqual([])
})

test('value search limits submission and select-all while draft choices leave history unchanged', async ({ page }) => {
  await seed(page)
  const panel = await open(page, '筛选')
  const search = panel.getByRole('textbox', { name: '搜索筛选值', exact: true })
  const before = await snapshot(page)
  const beforeHistory = await historyState(page)
  await search.fill('东')
  await expect(panel.getByRole('checkbox', { name: '东', exact: true })).toBeChecked()
  await expect(panel.getByRole('checkbox', { name: '西', exact: true })).toHaveCount(0)
  expect(await snapshot(page)).toEqual(before)
  expect(await historyState(page)).toEqual(beforeHistory)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([2, 4])
  expect((await snapshot(page)).sheets[0]!.autoFilter?.columns[0]).toEqual({ kind: 'values', selectedItems: ['东'] })
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  expect((await historyState(page)).undo).toBe(beforeHistory.undo + 1)
  const filtered = await snapshot(page)
  const filteredHistory = await historyState(page)
  await search.fill('西')
  await panel.getByRole('button', { name: /^全\s*选$/ }).click()
  await search.fill('')
  await expect(panel.getByRole('checkbox', { name: '东', exact: true })).not.toBeChecked()
  await expect(panel.getByRole('checkbox', { name: '西', exact: true })).toBeChecked()
  await expect(panel.locator('.data-actions').first()).toContainText('1 / 2 个值')
  expect(await snapshot(page)).toEqual(filtered)
  expect(await historyState(page)).toEqual(filteredHistory)
  await search.fill('西')
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 3])
  expect((await snapshot(page)).sheets[0]!.autoFilter?.columns[0]).toEqual({ kind: 'values', selectedItems: ['西'] })
  expect((await historyState(page)).undo).toBe(filteredHistory.undo + 1)
  await panel.locator('.ant-modal-close').click()
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([2, 4])
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 3])
})

test('condition filtering rejects invalid numeric input without mutating content or history', async ({ page }) => {
  await seed(page)
  const panel = await open(page, '筛选')
  await option(page, panel.getByRole('combobox', { name: /筛选字段/ }), 'B · 销售')
  await option(page, panel.getByRole('combobox', { name: /筛选方式/ }), '按条件筛选')
  await option(page, panel.getByRole('combobox', { name: '条件', exact: true }), '大于或等于')
  await option(page, panel.getByRole('combobox', { name: /比较值类型/ }), '数值或日期序号')
  await panel.getByRole('textbox', { name: '筛选比较值', exact: true }).fill('invalid')
  const before = await snapshot(page)
  const beforeHistory = await historyState(page)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect(panel.getByRole('alert')).toContainText('有效数值')
  expect(await snapshot(page)).toEqual(before)
  expect(await historyState(page)).toEqual(beforeHistory)
  await panel.getByRole('textbox', { name: '筛选比较值', exact: true }).fill('30')
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 2])
  await option(page, panel.getByRole('combobox', { name: /筛选字段/ }), 'A · 地区')
  await panel.getByRole('checkbox', { name: '西', exact: true }).uncheck()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 2, 4])
  expect(Object.keys((await snapshot(page)).sheets[0]!.autoFilter!.columns)).toEqual(['0', '1'])
  await option(page, panel.getByRole('combobox', { name: /筛选字段/ }), 'B · 销售')
  await expect(panel.getByRole('textbox', { name: '筛选比较值', exact: true })).toHaveValue('30')
  await panel.getByRole('button', { name: '清除此列条件', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([2, 4])
  expect(Object.keys((await snapshot(page)).sheets[0]!.autoFilter!.columns)).toEqual(['0'])
})

test('the custom two-condition form applies AND and OR atomically and preserves failed numeric drafts', async ({ page }) => {
  await seed(page)
  const panel = await open(page, '筛选')
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'B · 销售')
  await option(page, panel.getByRole('combobox', { name: '筛选方式', exact: true }), '自定义复合条件')
  await option(page, panel.getByRole('combobox', { name: '条件 1', exact: true }), '大于')
  await option(page, panel.getByRole('combobox', { name: '比较值 1 类型', exact: true }), '数值或日期序号')
  await panel.getByRole('textbox', { name: '自定义比较值 1', exact: true }).fill('15')
  await option(page, panel.getByRole('combobox', { name: '条件 2', exact: true }), '小于')
  await option(page, panel.getByRole('combobox', { name: '比较值 2 类型', exact: true }), '数值或日期序号')
  await panel.getByRole('textbox', { name: '自定义比较值 2', exact: true }).fill('invalid')
  const before = await snapshot(page), history = await historyState(page)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect(panel.getByRole('alert')).toContainText('有效数值')
  await expect(panel.getByRole('textbox', { name: '自定义比较值 2', exact: true })).toHaveValue('invalid')
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(history)
  await panel.getByRole('textbox', { name: '自定义比较值 2', exact: true }).fill('35')
  await panel.getByRole('radio', { name: '并且', exact: true }).check()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([1, 4])
  expect((await historyState(page)).undo).toBe(history.undo + 1)
  await panel.getByRole('radio', { name: '或者', exact: true }).check()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([])
  await panel.locator('.ant-modal-close').click()
  await page.getByRole('button', { name: '筛选第 2 列', exact: true }).click()
  await expect(panel.getByRole('radio', { name: '或者', exact: true })).toBeChecked()
  await expect(panel.getByRole('textbox', { name: '自定义比较值 1', exact: true })).toHaveValue('15')
  await expect(panel.getByRole('textbox', { name: '自定义比较值 2', exact: true })).toHaveValue('35')
})

test('date tree group checks preserve both timestamps and cancellation leaves model and history unchanged', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('B2:B5').setValues([[45292], [45292.5], [45293], [45323]])
    sheet.getRange('B2:B5').setNumberFormat('yyyy-mm-dd hh:mm')
  })
  const panel = await open(page, '筛选')
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'B · 销售')
  const tree = panel.getByRole('tree', { name: '筛选值分组', exact: true })
  await expect(tree).toBeVisible()
  const before = await snapshot(page), history = await historyState(page)
  await panel.getByRole('button', { name: '全不选', exact: true }).click()
  const year = tree.getByRole('checkbox', { name: /2024\s*\(4\)/ })
  await year.click()
  await expect(year).toBeChecked()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(history)
  await panel.locator('.ant-modal-close').click()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(history)
  await open(page, '筛选')
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'B · 销售')
  await panel.getByRole('textbox', { name: '搜索筛选值', exact: true }).fill('2024-01-01')
  await panel.getByRole('button', { name: /^全\s*选$/ }).click()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.columns[1]).toEqual({ kind: 'values', selectedItems: [45292, 45292.5] })
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([3, 4])
  expect((await historyState(page)).undo).toBe(history.undo + 1)
})

test('composition keeps the custom filter draft and disables changing its rule or submitting it until input ends', async ({ page }) => {
  await seed(page)
  const panel = await open(page, '筛选')
  await option(page, panel.getByRole('combobox', { name: '筛选方式', exact: true }), '自定义复合条件')
  await option(page, panel.getByRole('combobox', { name: '条件 1', exact: true }), '包含')
  const input = panel.getByRole('textbox', { name: '自定义比较值 1', exact: true })
  await input.fill('东')
  const before = await snapshot(page), history = await historyState(page)
  await input.dispatchEvent('compositionstart', { data: '' })
  await expect(panel.getByRole('combobox', { name: '条件 1', exact: true })).toBeDisabled()
  await expect(panel.getByRole('combobox', { name: '条件 2', exact: true })).toBeDisabled()
  await expect(panel.getByRole('button', { name: '应用筛选', exact: true })).toBeDisabled()
  await input.press('Enter')
  await expect(input).toHaveValue('东')
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(history)
  await input.dispatchEvent('compositionend', { data: '东' })
  await expect(panel.getByRole('button', { name: '应用筛选', exact: true })).toBeEnabled()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([2, 4])
})

test('custom multi-key sorting keeps headers and complete rows and is one reversible action', async ({ page }) => {
  await seed(page)
  const panel = await open(page, '自定义排序')
  await panel.getByRole('button', { name: '添加排序条件', exact: true }).click()
  await option(page, panel.getByRole('combobox', { name: /排序方向 2/ }), '降序')
  const before = await snapshot(page), beforeHistory = await historyState(page)
  await panel.getByRole('button', { name: '应用排序', exact: true }).click()
  await expect(panel.getByRole('status')).toContainText('已完成排序')
  await expect.poll(async () => { const model = await snapshot(page); return [model.sheets[0]!.cells['1:2']?.value, model.sheets[0]!.cells['2:2']?.value, model.sheets[0]!.cells['3:2']?.value, model.sheets[0]!.cells['4:2']?.value] }).toEqual(['c', 'a', 'd', 'b'])
  expect((await snapshot(page)).sheets[0]!.cells['0:0']?.value).toBe('地区')
  expect((await historyState(page)).undo).toBe(beforeHistory.undo + 1)
  const sorted = await snapshot(page)
  await panel.locator('.ant-modal-close').click()
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['1:2']?.value).toBe('a')
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['1:2']?.value).toBe('c')
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(sorted.sheets[0]!.cells)
})

test('custom sort combines a cell color with another level on the same column and restores it from history', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('K18:L21').setValues([['Key', 'ID'], [4, 'blue'], [7, 'red-high'], [2, 'red-low']])
    sheet.getRange('K19').setBackground('#0000ff'); sheet.getRange('K20:K21').setBackground('#ff0000')
  })
  await selectAddress(page, 'K18:L21')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button', { name: '排序和筛选', exact: true }).click()
  await page.getByRole('menuitem', { name: '自定义排序', exact: true }).click()
  await page.getByRole('dialog', { name: '排序区域', exact: true }).getByRole('button', { name: '确认区域', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '排序与筛选', exact: true })
  await option(page, panel.getByRole('combobox', { name: '排序依据 1', exact: true }), '单元格颜色')
  await option(page, panel.getByRole('combobox', { name: '排序颜色 1', exact: true }), '#ff0000')
  await panel.getByRole('button', { name: '添加排序条件', exact: true }).click()
  await panel.getByRole('button', { name: '应用排序', exact: true }).click()
  await expect(panel.getByRole('status')).toContainText('已完成排序')
  const sorted = (await snapshot(page)).sheets[0]!
  expect(sorted.sortInfo?.criteria).toEqual([{ column: 10, direction: 'ascending', by: { kind: 'cellColor', color: '#ff0000' } }, { column: 10, direction: 'ascending' }])
  expect([18, 19, 20].map(row => sorted.cells[`${row}:11`]?.value)).toEqual(['red-low', 'red-high', 'blue'])
  await panel.locator('.ant-modal-close').click()
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]?.cells['18:11']?.value).toBe('blue')
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]?.cells['18:11']?.value).toBe('red-low')
})

test('horizontal custom sort moves complete columns and reopens the applied worksheet state without sorting again', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('K18:N19').setValues([['Key', 'b', 'A', 'B'], ['Value', 11, 22, 33]])
  })
  await selectAddress(page, 'K18:N19')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button', { name: '排序和筛选', exact: true }).click()
  await page.getByRole('menuitem', { name: '自定义排序', exact: true }).click()
  const reminder = page.getByRole('dialog', { name: '排序区域', exact: true })
  await option(page, reminder.getByRole('combobox', { name: '排序方向', exact: true }), '从左到右（按行键排序）')
  await reminder.getByRole('button', { name: '确认区域', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '排序与筛选', exact: true })
  const header = panel.getByRole('switch', { name: '排序包含标题列', exact: true })
  if (await header.getAttribute('aria-checked') !== 'true') await header.click()
  await panel.getByRole('button', { name: '应用排序', exact: true }).click()
  await expect(panel.getByRole('status')).toContainText('已完成排序')
  const sorted = (await snapshot(page)).sheets[0]!
  expect(sorted.sortInfo).toMatchObject({ orientation: 'leftToRight', range: { startRow: 17, endRow: 18, startCol: 11, endCol: 13 },
    criteria: [{ column: 17, direction: 'ascending' }] })
  expect([10, 11, 12, 13].map(col => sorted.cells[`18:${col}`]?.value)).toEqual(['Value', 22, 11, 33])
  await panel.locator('.ant-modal-close').click()
  const reopened = await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const saved = JSON.parse(JSON.stringify(officeAPI.getActiveWorkbook()!.save()))
    const book = officeAPI.createWorkbook({ ...saved, id: 'horizontal-sort-reopened' }), sheet = book.getActiveSheet()!
    return { sortInfo: studio.getWorkbookModel(book.getId())!.sheets[0]!.sortInfo, values: sheet.getRange('K19:N19').getValues() }
  })
  expect(reopened).toEqual({ sortInfo: sorted.sortInfo, values: [['Value', 22, 11, 33]] })
})

test('custom range cancellation leaves content/history/selection unchanged and extended sorting keeps the original active column', async ({ page }) => {
  await seed(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('B2'); await name.press('Enter')
  const before = await snapshot(page), depth = await historyState(page), ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button', { name: '排序和筛选', exact: true }).click()
  await page.getByRole('menuitem', { name: '自定义排序', exact: true }).click()
  const reminder = page.getByRole('dialog', { name: '排序区域', exact: true })
  await expect(reminder).toBeVisible(); await reminder.getByRole('radio', { name: '扩展选定区域', exact: true }).check()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await reminder.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(reminder).toBeHidden()
  await expect(name).toHaveValue('B2'); expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  const panel = await open(page, '自定义排序', 'extend')
  await expect(panel.getByRole('textbox', { name: '排序筛选数据区域', exact: true })).toHaveValue('A1:C5')
  await expect(panel.locator('.data-sort-key').first()).toContainText('B · 销售')
  await option(page, panel.getByRole('combobox', { name: '排序方向 1', exact: true }), '降序')
  await panel.getByRole('button', { name: '应用排序', exact: true }).click()
  await expect(panel.getByRole('status')).toContainText('已完成排序')
  const sorted = await snapshot(page)
  expect([1, 2, 3, 4].map(row => sorted.sheets[0]!.cells[`${row}:2`]?.value)).toEqual(['d', 'c', 'b', 'a'])
  expect(sorted.sheets[0]!.cells['0:1']?.value).toBe('销售'); expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('a single-row smart filter extends downward without absorbing adjacent columns', async ({ page }) => {
  await seed(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), before = await snapshot(page), depth = await historyState(page)
  await name.fill('A1:B1'); await name.press('Enter')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.data.filter"]').getByRole('button', { name: /^筛\s*选$/ }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.range).toEqual({ startRow: 0, endRow: 4, startCol: 0, endCol: 1 })
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

async function seedStructuredTable(page: Page): Promise<void> {
  await seed(page)
  await evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const book = officeAPI.createWorkbook({ id: 'toolbar-structured-table', name: '表格筛选' }), sheet = book.getActiveSheet()!
    sheet.getRange('C3:E8').setValues([['Region', 'Sales', 'ID'], ['East', 30, 'a'], ['West', 10, 'b'], ['East', 20, 'c'], ['West', 40, 'd'], ['TOTAL', 100, 'summary']])
    sheet.getRange('H1:H2').setValues([['Other filter'], ['keep']]); sheet.setAutoFilter('H1:H2')
    studio.executeCommandSync('sheet.command.add-table', { unitId: book.getId(), sheetId: sheet.getSheetId(), id: 'orders', name: 'Orders', range: 'C3:E8' })
    const saved = book.save(), table = saved.tables![0]!
    table.showTotalsRow = true; table.columns[1]!.showFilterButton = false
    officeAPI.createWorkbook({ ...saved, id: 'toolbar-structured-table-live' })
  })
  await expect(page.locator('[data-filter-table="orders"][data-filter-column="2"]')).toBeVisible()
}

test('structured table header applies and clears its own values while preserving worksheet filter and totals', async ({ page }) => {
  await seedStructuredTable(page)
  const initial = await snapshot(page), depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await expect(panel).toBeVisible(); await expect(panel.getByRole('textbox', { name: '排序筛选数据区域' })).toHaveValue('C3:E8')
  await expect(panel.getByRole('textbox', { name: '排序筛选数据区域' })).toHaveAttribute('readonly')
  await expect(panel.getByRole('checkbox', { name: 'TOTAL', exact: true })).toHaveCount(0)
  await panel.getByRole('checkbox', { name: 'West', exact: true }).uncheck()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([4, 6])
  expect((await snapshot(page)).sheets[0]!.autoFilter).toEqual(initial.sheets[0]!.autoFilter)
  expect((await snapshot(page)).sheets[0]!.cells['7:2']).toEqual(initial.sheets[0]!.cells['7:2'])
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await panel.getByRole('button', { name: '清除此列条件', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([])
  await panel.getByRole('button', { name: '重新应用筛选', exact: true }).click()
  expect((await historyState(page)).undo).toBe(depth.undo + 2)
})

test('table sorting starts on the active column and keeps title/totals with one undo record', async ({ page }) => {
  await seedStructuredTable(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), ribbon = page.getByTestId('workbench-ribbon')
  await name.fill('D4'); await name.press('Enter')
  const before = await snapshot(page), depth = await historyState(page)
  await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.menu.sort"]').getByRole('button', { name: '排序和筛选', exact: true }).click()
  await page.getByRole('menuitem', { name: '自定义排序', exact: true }).click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await expect(panel).toBeVisible(); await expect(page.getByRole('dialog', { name: '排序区域', exact: true })).toHaveCount(0)
  await expect(panel.locator('.data-sort-key').first()).toContainText('Sales')
  await expect(panel.getByRole('switch', { name: '排序包含标题行', exact: true })).toBeDisabled()
  await panel.getByRole('button', { name: '应用排序', exact: true }).click()
  await expect(panel.getByRole('status')).toContainText('已完成排序')
  const sorted = await snapshot(page)
  expect([3, 4, 5, 6].map(row => sorted.sheets[0]!.cells[`${row}:4`]?.value)).toEqual(['b', 'c', 'a', 'd'])
  expect(sorted.sheets[0]!.cells['2:2']).toEqual(before.sheets[0]!.cells['2:2'])
  expect(sorted.sheets[0]!.cells['7:2']).toEqual(before.sheets[0]!.cells['7:2'])
  expect(sorted.tables![0]!.sortInfo?.criteria[0]!.columnId).toBe(before.tables![0]!.columns[1]!.id)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await panel.locator('.ant-modal-close').click()
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  expect((await snapshot(page)).tables![0]!.sortInfo).toBeUndefined()
})

test('table filter button visibility preserves criteria and draft cancellation preserves model and history', async ({ page }) => {
  await seedStructuredTable(page)
  await expect(page.locator('[data-filter-table="orders"][data-filter-column="3"]')).toHaveCount(0)
  const before = await snapshot(page), depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('checkbox', { name: 'East', exact: true }).uncheck(); await panel.locator('.ant-modal-close').click()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const table = officeAPI.getActiveWorkbook()!.getActiveSheet()!.getTableById('orders')!
    table.setFilterCriteria(0, { kind: 'values', selectedItems: ['East'] }); table.setShowAutoFilter(false)
  })
  await expect(page.locator('[data-filter-table="orders"]')).toHaveCount(0)
  expect((await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([4, 6])
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), ribbon = page.getByTestId('workbench-ribbon')
  await name.fill('C4'); await name.press('Enter'); await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.data.filter"]').getByRole('button', { name: /^筛\s*选$/ }).click()
  await expect(page.locator('[data-filter-table="orders"][data-filter-column="2"]')).toBeVisible()
  expect((await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([4, 6])
  expect((await snapshot(page)).sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
})

test('headerless table filters include row zero through the shared panel and preserve totals on reopen', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = officeAPI.getActiveWorkbook()!.save(), sheet = saved.sheets[0]!, table = saved.tables![0]!
    const cells: typeof sheet.cells = {}
    for (let row = 3; row <= 7; row++) for (let column = 2; column <= 4; column++) {
      const cell = sheet.cells[`${row}:${column}`]!
      cells[`${row - 3}:${column}`] = { ...cell, id: `${row - 3}:${column}`, row: row - 3 }
    }
    sheet.cells = cells; sheet.autoFilter = undefined
    table.range = { startRow: 0, endRow: 4, startCol: 2, endCol: 4 }; table.showHeaderRow = false
    officeAPI.createWorkbook({ ...saved, id: 'toolbar-headerless-table' })
  })
  await expect(page.locator('[data-filter-table="orders"]')).toHaveCount(0)
  const name = page.getByRole('textbox', { name: '名称框', exact: true }), ribbon = page.getByTestId('workbench-ribbon')
  await name.fill('C1'); await name.press('Enter'); await ribbon.getByRole('tab', { name: '数据', exact: true }).click()
  await ribbon.locator('[data-ribbon-item="sheet.data.filter"]').getByRole('button', { name: '筛选选项', exact: true }).click()
  await page.getByRole('menuitem', { name: '筛选条件', exact: true }).click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('checkbox', { name: 'East', exact: true }).uncheck(); await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([0, 2])
  expect((await snapshot(page)).sheets[0]!.cells['4:2']?.value).toBe('TOTAL')
  await panel.locator('.ant-modal-close').click()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.createWorkbook({ ...officeAPI.getActiveWorkbook()!.save(), id: 'toolbar-headerless-table-reopened' })
  })
  expect((await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([0, 2])
})

async function openStructuredCondition(page: Page): Promise<Locator> {
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'Sales')
  await option(page, panel.getByRole('combobox', { name: '筛选方式', exact: true }), '表格日期、动态与逻辑条件')
  return panel
}

test('structured condition form applies average/top-N over data only and restores the typed rule when reopened', async ({ page }) => {
  await seedStructuredTable(page)
  let panel = await openStructuredCondition(page)
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 类型', exact: true }), '数字')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 比较', exact: true }), '高于平均值')
  const before = await historyState(page)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([4, 5])
  expect((await historyState(page)).undo).toBe(before.undo + 1)
  await panel.locator('.ant-modal-close').click()
  panel = await openStructuredCondition(page)
  await expect(panel.getByRole('combobox', { name: '表格条件 1 比较', exact: true }).locator('..')).toContainText('高于平均值')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 比较', exact: true }), '前 N 项（包含并列）')
  const count = panel.getByRole('spinbutton', { name: '表格条件 1 数值', exact: true })
  await count.fill('1'); await count.press('Tab')
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([3, 4, 5])
  expect((await snapshot(page)).tables![0]!.autoFilter?.columns[3]).toEqual({ kind: 'tableCondition', filterInfo: { conditionType: 'number', compareType: 'topN', expectedValue: 1 } })
})

test('nested condition Form edits real AND/OR predicates and preserves them through undo/redo', async ({ page }) => {
  await seedStructuredTable(page)
  const initialFilter = (await snapshot(page)).tables![0]!.autoFilter
  const panel = await openStructuredCondition(page)
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 类型', exact: true }), '逻辑组合')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1.1 类型', exact: true }), '数字')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1.1 比较', exact: true }), '大于')
  await panel.getByRole('textbox', { name: '表格条件 1.1 数值', exact: true }).fill('20')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1.2 类型', exact: true }), '逻辑组合')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1.2 比较', exact: true }), '或者（OR）')
  for (const [path, value] of [['1.2.1', '10'], ['1.2.2', '40']]) {
    await option(page, panel.getByRole('combobox', { name: `表格条件 ${path} 类型`, exact: true }), '数字')
    await panel.getByRole('textbox', { name: `表格条件 ${path} 数值`, exact: true }).fill(value)
  }
  const before = await historyState(page)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([3, 4, 5])
  const filtered = await snapshot(page)
  expect((await historyState(page)).undo).toBe(before.undo + 1)
  await panel.locator('.ant-modal-close').click()
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).tables![0]!.autoFilter).toEqual(initialFilter)
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  expect((await snapshot(page)).tables![0]!.autoFilter).toEqual(filtered.tables![0]!.autoFilter)
})

test('date condition keeps invalid ISO and composition drafts and applies the Excel compatibility date after composition ends', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('D4:D7').setValues([[59], [60], [61], [61.5]])
  })
  const panel = await openStructuredCondition(page)
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 类型', exact: true }), '日期')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 日期输入方式', exact: true }), 'ISO日期时间（含1900兼容日）')
  const input = panel.getByRole('textbox', { name: '表格条件 1 比较值', exact: true }), before = await snapshot(page), history = await historyState(page)
  await input.fill('2026-02-30'); await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect(panel.getByRole('alert')).toBeVisible(); await expect(input).toHaveValue('2026-02-30')
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(history)
  await input.dispatchEvent('compositionstart'); await input.fill('1900-02-29')
  await expect(input).toBeEnabled(); await expect(panel.getByRole('button', { name: '应用筛选', exact: true })).toBeDisabled()
  expect(await snapshot(page)).toEqual(before)
  await input.dispatchEvent('compositionend'); await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([3, 5, 6])
  expect((await snapshot(page)).tables![0]!.autoFilter?.columns[3]).toEqual({ kind: 'tableCondition', filterInfo: { conditionType: 'date', compareType: 'equal', expectedValue: '1900-02-29' } })
})

test('table left-column insertion shifts the trailing row band, closes the old owner and retains one undo/redo identity', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('H4').setValue('tail'); sheet.getRange('C1').setValue('above')
  })
  const before = await snapshot(page), depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('button', { name: '向左插入 1 个表格列', exact: true }).click()
  await expect(panel).toBeHidden()
  const inserted = await snapshot(page), table = inserted.tables![0]!
  expect(table.range).toEqual({ ...before.tables![0]!.range, endCol: 5 })
  expect(table.columns.slice(1).map(column => column.id)).toEqual(before.tables![0]!.columns.map(column => column.id))
  expect(inserted.sheets[0]!.cells['2:2']?.value).toBe(table.columns[0]!.name)
  expect(inserted.sheets[0]!.cells['3:8']?.value).toBe('tail'); expect(inserted.sheets[0]!.cells['0:2']?.value).toBe('above')
  expect(inserted.sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await expect(page.getByRole('textbox', { name: '名称框', exact: true })).toHaveValue('C3')
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).tables).toEqual(before.tables); expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  expect((await snapshot(page)).tables![0]!.columns.map(column => column.id)).toEqual(table.columns.map(column => column.id))
})

test('table right-column insertion appends after the active last column and delete removes the selected stable column', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="4"]').click()
  let panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('button', { name: '向右插入 1 个表格列', exact: true }).click(); await expect(panel).toBeHidden()
  const appended = await snapshot(page)
  expect(appended.tables![0]!.range.startCol).toBe(2); expect(appended.tables![0]!.range.endCol).toBe(5)
  expect(appended.tables![0]!.columns.slice(0, 3).map(column => column.id)).toEqual(before.tables![0]!.columns.map(column => column.id))
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'Sales')
  await panel.getByRole('button', { name: '删除表格列', exact: true }).click(); await expect(panel).toBeHidden()
  const removed = await snapshot(page)
  expect(removed.tables![0]!.columns.map(column => column.id)).toEqual([before.tables![0]!.columns[0]!.id, before.tables![0]!.columns[2]!.id, appended.tables![0]!.columns[3]!.id])
  expect(removed.sheets[0]!.cells['3:3']?.value).toBe('a')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getTableById('orders')!.removeColumnsAt(3, 2)
  })
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  await expect(page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true }).getByRole('button', { name: '删除表格列', exact: true })).toBeDisabled()
})

test('table-column partial merge confirmation cancels without mutation and confirms with one reversible transaction', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = officeAPI.getActiveWorkbook()!.save()
    saved.sheets[0]!.mergedRanges = [{ startRow: 1, endRow: 3, startCol: 7, endCol: 7 }]
    officeAPI.createWorkbook({ ...saved, id: 'table-column-merge' })
  })
  const before = await snapshot(page), depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('button', { name: '向左插入 1 个表格列', exact: true }).click()
  const confirmation = page.getByRole('dialog', { name: '拆分合并并移动表格列', exact: true })
  await expect(confirmation).toBeVisible(); expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await confirmation.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(confirmation).toBeHidden(); expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await panel.getByRole('button', { name: '向左插入 1 个表格列', exact: true }).click()
  await confirmation.getByRole('button', { name: '确认拆分并继续', exact: true }).click()
  await expect(confirmation).toBeHidden(); await expect(panel).toBeHidden()
  expect((await snapshot(page)).sheets[0]!.mergedRanges).toEqual([]); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).sheets[0]!.mergedRanges).toEqual(before.sheets[0]!.mergedRanges)
  expect((await snapshot(page)).tables).toEqual(before.tables)
})

test('table row controls insert several data rows through the column band and keep one save/undo/redo result', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('C12').setValue('tail'); sheet.getRange('B12').setValue('left')
  })
  const before = await snapshot(page), depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('spinbutton', { name: '表格数据行号', exact: true }).fill('5')
  await panel.getByRole('spinbutton', { name: '表格编辑行数', exact: true }).fill('2')
  await panel.getByRole('button', { name: '在上方插入表格行', exact: true }).click(); await expect(panel).toBeHidden()
  const inserted = await snapshot(page)
  expect(inserted.tables![0]!.range.endRow).toBe(9); expect(inserted.sheets[0]!.cells['13:2']?.value).toBe('tail')
  expect(inserted.sheets[0]!.cells['11:1']?.value).toBe('left'); expect(inserted.sheets[0]!.cells['9:2']?.value).toBe('TOTAL')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).tables).toEqual(before.tables); expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click(); expect((await snapshot(page)).tables).toEqual(inserted.tables)
})

test('table calculated-column form fills data only, appends before totals and stopping retains existing formula values', async ({ page }) => {
  await seedStructuredTable(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'Sales')
  const formula = panel.getByRole('textbox', { name: '表格计算列公式', exact: true })
  await formula.fill('=1+1'); await panel.getByRole('checkbox', { name: '每行使用单格数组公式', exact: true }).check()
  const depth = await historyState(page)
  await panel.getByRole('button', { name: '应用到此表格列', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.cells['3:3']?.value).toBe(2)
  const filled = await snapshot(page)
  expect(filled.sheets[0]!.cells['7:3']?.value).toBe(100); expect(filled.sheets[0]!.cells['3:3']?.metadata?.nativeFormula).toEqual({ type: 'array', formula: '=1+1' })
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await panel.getByRole('spinbutton', { name: '表格编辑行数', exact: true }).fill('2')
  await panel.getByRole('button', { name: '在表末追加数据行', exact: true }).click(); await expect(panel).toBeHidden()
  expect((await snapshot(page)).sheets[0]!.cells['8:3']?.formula).toBe('=1+1'); expect((await snapshot(page)).sheets[0]!.cells['9:3']?.value).toBe(100)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'Sales')
  const beforeStop = await snapshot(page)
  await panel.getByRole('button', { name: '停止此列自动填充', exact: true }).click()
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(beforeStop.sheets[0]!.cells)
  await panel.getByRole('button', { name: '在表末追加数据行', exact: true }).click(); await expect(panel).toBeHidden()
  expect((await snapshot(page)).sheets[0]!.cells['9:3']?.formula ?? null).toBeNull()
})

test('table-row split-merge confirmation cancels unchanged and commits the confirmed row shift as one undo item', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, saved = book.save()
    saved.sheets[0]!.mergedRanges = [{ startRow: 11, endRow: 11, startCol: 1, endCol: 2 }]
    officeAPI.createWorkbook({ ...saved, id: 'table-row-merge-live' })
  })
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true }), before = await snapshot(page), depth = await historyState(page)
  await panel.getByRole('button', { name: '在表末追加数据行', exact: true }).click()
  const confirm = page.getByRole('dialog', { name: '拆分合并并移动表格行', exact: true })
  await confirm.getByRole('button', { name: /^取\s*消$/ }).click(); expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await panel.getByRole('button', { name: '在表末追加数据行', exact: true }).click()
  await confirm.getByRole('button', { name: '确认拆分并继续', exact: true }).click(); await expect(panel).toBeHidden()
  expect((await snapshot(page)).sheets[0]!.mergedRanges).toEqual([]); expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('table context menu exposes the fixed insert/remove groups and uses the selected data rows for the same public command', async ({ page }) => {
  await seedStructuredTable(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('C5'); await name.press('Enter')
  const point = await visibleCellPoint(page, 4, 2), before = await snapshot(page), depth = await historyState(page)
  await page.getByRole('grid', { name: '工作表画布', exact: true }).click({ position: { x: point.x, y: point.y }, button: 'right' })
  await page.getByRole('menuitem', { name: '表格插入', exact: true }).hover()
  await page.getByRole('menuitem', { name: '插入表格行', exact: true }).click()
  expect((await snapshot(page)).tables![0]!.range.endRow).toBe(before.tables![0]!.range.endRow + 1)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

// Deferred settings coverage: these declarations have not been run in this implementation phase.
async function openTableConfig(page: Page, action: string, title: string): Promise<Locator> {
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: / · 排序与筛选$/ })
  await expect(panel).toBeVisible(); await panel.getByRole('button', { name: action, exact: true }).click()
  const modal = page.getByRole('dialog', { name: title, exact: true }); await expect(modal).toBeVisible(); return modal
}

test('table settings keep fixed action order and rename formulas with one undo item and an internal reopening', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('J1').setFormula('=SUM(Orders[Sales])')
  })
  await calculationSettled(page)
  const before = await snapshot(page), depth = await historyState(page)
  const modal = await openTableConfig(page, '重命名表格', '重命名表格')
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  expect(await panel.locator('.table-config-actions').first().getByRole('button').allTextContents()).toEqual(['重命名表格', '调整表格范围', '表格样式', '表格设置', '删除表格定义'])
  await modal.getByRole('textbox', { name: '表格名称', exact: true }).fill('Revenue')
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click()
  await expect(modal).toBeHidden(); await expect(panel).toBeHidden()
  const renamed = await snapshot(page)
  expect(renamed.tables![0]!.name).toBe('Revenue'); expect(renamed.sheets[0]!.cells['0:9']?.formula).toBe('=SUM(Revenue[Sales])')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).tables).toEqual(before.tables); expect((await snapshot(page)).sheets[0]!.cells['0:9']?.formula).toBe('=SUM(Orders[Sales])')
  await ribbon.getByRole('button', { name: /^重\s*做$/ }).click()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, saved = book.save(); officeAPI.disposeUnit(book.getId()); officeAPI.createWorkbook(saved)
  })
  expect((await snapshot(page)).tables).toEqual(renamed.tables); expect((await snapshot(page)).sheets[0]!.cells['0:9']?.formula).toBe('=SUM(Revenue[Sales])')
})

test('resizing through the range dialog preserves intersecting fields and body/tail coordinates while hydrating new headings', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('B3').setValue('Region'); sheet.getRange('F3').setValue('Extra'); sheet.getRange('C12').setValue('tail')
  })
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '调整表格范围', '调整表格范围')
  await modal.getByRole('textbox', { name: '新表格范围', exact: true }).fill('B3:F9')
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page), table = after.tables![0]!
  expect(table.range).toEqual({ startRow: 2, endRow: 8, startCol: 1, endCol: 5 }); expect(table.columns.slice(1, 4).map(column => column.id)).toEqual(before.tables![0]!.columns.map(column => column.id))
  expect(table.columns[0]!.name).toBe('Region_2'); expect(after.sheets[0]!.cells['2:1']?.value).toBe('Region_2'); expect(after.sheets[0]!.cells['2:5']?.value).toBe('Extra')
  expect(after.sheets[0]!.cells['11:2']?.value).toBe('tail'); expect(after.sheets[0]!.cells['7:2']?.value).toBe('TOTAL')
  for (const row of [3, 4, 5, 6]) expect(after.sheets[0]!.cells[`${row}:3`]?.value).toBe(before.sheets[0]!.cells[`${row}:3`]?.value)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('choosing a table theme reaches actual Canvas styles and survives theme-independent cell content', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '表格样式', '表格样式')
  await option(page, modal.getByRole('combobox', { name: '表格样式', exact: true }), 'table-default-2')
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page)
  expect(after.tables![0]!.styleName).toBe('table-default-2'); expect(after.sheets[0]!.cells['2:3']?.style.fill).toBe('#31C48D')
  expect(after.sheets[0]!.cells['3:3']?.value).toBe(before.sheets[0]!.cells['3:3']?.value); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const painted = await page.evaluate(async () => {
    const loaded = performance.getEntriesByType('resource'), resolve = (suffix: string) => loaded.filter(entry => new URL(entry.name).pathname.replace(/\.ts$/, '').endsWith(suffix.replace(/\.ts$/, ''))).at(-1)!.name
    const { studio } = await import(resolve('/src/runtime.ts')) as Runtime
    const { toExcelWorkbookView } = await import(resolve('/services/excelViewAdapter.ts')) as ViewAdapter
    return toExcelWorkbookView(studio.getWorkbookModel(studio.activeWorkbookId)!).sheets[0]!.cells.D3!.background
  })
  expect(painted).toBe('#31C48D')
})

test('settings combine header/filter flags and CSE calculation over the final real data boundary in one history item', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格标题行', exact: true }).uncheck()
  await modal.getByRole('checkbox', { name: '显示表格筛选按钮', exact: true }).uncheck()
  await modal.getByRole('checkbox', { name: '同时更新此字段计算列', exact: true }).check()
  await option(page, modal.getByRole('combobox', { name: '配置计算列字段', exact: true }), 'Sales')
  await modal.getByRole('textbox', { name: '配置计算列公式', exact: true }).fill('=1+1')
  await modal.getByRole('checkbox', { name: '每行使用单格数组公式', exact: true }).check()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  await calculationSettled(page)
  const after = await snapshot(page)
  expect(after.tables![0]!.showHeaderRow).toBe(false); expect(after.tables![0]!.showAutoFilter).toBe(false)
  expect(after.sheets[0]!.cells['2:3']?.formula).toBe('=1+1'); expect(after.sheets[0]!.cells['2:3']?.metadata?.nativeFormula).toEqual({ type: 'array', formula: '=1+1' })
  expect(after.sheets[0]!.cells['6:3']?.value).toBe(2); expect(after.sheets[0]!.cells['7:3']?.value).toBe(100)
  await expect(page.locator('[data-filter-table="orders"]')).toHaveCount(0); expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('deleting a table cancels unchanged then preserves data, invalidates references and restores the definition with one undo', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('J1').setFormula('=SUM(Orders[Sales])')
  })
  await calculationSettled(page)
  const before = await snapshot(page), depth = await historyState(page)
  let modal = await openTableConfig(page, '删除表格定义', '删除表格定义')
  await modal.getByRole('button', { name: /^取\s*消$/ }).click(); expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('button', { name: '删除表格定义', exact: true }).click(); modal = page.getByRole('dialog', { name: '删除表格定义', exact: true })
  await modal.getByRole('button', { name: '确认删除表格', exact: true }).click(); await expect(modal).toBeHidden(); await expect(panel).toBeHidden()
  const after = await snapshot(page)
  expect(after.tables).toEqual([]); expect(after.sheets[0]!.cells['0:9']?.formula).toBe('=SUM(#REF!)'); expect(after.sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
  for (const key of ['2:2', '3:3', '7:3']) expect(after.sheets[0]!.cells[key]?.value).toBe(before.sheets[0]!.cells[key]?.value)
  await expect(page.locator('[data-filter-table="orders"]')).toHaveCount(0); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon')
  await ribbon.getByRole('tab', { name: '开始', exact: true }).click(); await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).tables).toEqual(before.tables); expect((await snapshot(page)).sheets[0]!.cells['0:9']?.formula).toBe('=SUM(Orders[Sales])')
})

test('configuration modal blocks composition submission and rejects a document revision that invalidates its owner', async ({ page }) => {
  await seedStructuredTable(page)
  const modal = await openTableConfig(page, '重命名表格', '重命名表格'), input = modal.getByRole('textbox', { name: '表格名称', exact: true })
  await input.fill('Revenue'); await input.dispatchEvent('compositionstart')
  await expect(modal.getByRole('button', { name: '应用表格配置', exact: true })).toBeDisabled()
  await expect(modal.getByRole('button', { name: /^取\s*消$/ })).toBeDisabled()
  await input.dispatchEvent('compositionend'); await expect(modal.getByRole('button', { name: '应用表格配置', exact: true })).toBeEnabled()
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('C12').setValue('new revision')
  })
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click()
  await expect(modal.getByRole('alert')).toContainText('版本已更改'); expect((await snapshot(page)).tables![0]!.name).toBe('Orders')
})

// Deferred auto-expansion/input/Tab coverage; no browser has been started for this batch.
async function seedAutoExpandingTable(page: Page, totals = false, merge = false): Promise<void> {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }, { totals, merge }) => {
    const book = officeAPI.getActiveWorkbook()!, saved = book.save(), table = saved.tables![0]!, sheet = saved.sheets[0]!
    table.showTotalsRow = totals; table.autoFilter = null
    if (!totals) table.range.endRow = 6
    table.columns[1]!.formula = '=1+1'; table.columns[1]!.formulaIsArray = true
    delete sheet.cells['7:2']; delete sheet.cells['7:3']; delete sheet.cells['7:4']
    if (totals) for (const [column, value] of [[2, 'TOTAL'], [3, 100], [4, 'summary']] as const) {
      sheet.cells[`7:${column}`] = { ...sheet.cells[`6:${column}`]!, id: `7:${column}`, row: 7, col: column, value, formula: null }
    }
    sheet.cells['11:2'] = { ...sheet.cells['3:2']!, id: '11:2', row: 11, col: 2, value: 'tail', formula: null }
    if (merge) sheet.mergedRanges = [{ startRow: 11, endRow: 11, startCol: 1, endCol: 2 }]
    officeAPI.createWorkbook({ ...saved, id: 'toolbar-auto-expand' })
  }, { totals, merge })
}
async function selectAddress(page: Page, address: string): Promise<void> {
  const input = page.getByRole('textbox', { name: '名称框', exact: true }); await input.fill(address); await input.press('Enter')
}
async function pasteGridText(page: Page, text: string): Promise<void> {
  await page.getByRole('grid', { name: '工作表画布', exact: true }).evaluate((element, text) => {
    const data = new DataTransfer(); data.setData('text/plain', text)
    element.dispatchEvent(new ClipboardEvent('paste', { bubbles: true, cancelable: true, clipboardData: data }))
  }, text)
}

test('typing below a table grows it with missing calculated peers and one undo item', async ({ page }) => {
  await seedAutoExpandingTable(page); await selectAddress(page, 'C8')
  const before = await snapshot(page), depth = await historyState(page), grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('F2'); const editor = page.locator('.canvas-cell-input input'); await editor.fill('North'); await editor.press('Enter')
  const after = await snapshot(page)
  expect(after.tables![0]!.range.endRow).toBe(7); expect(after.sheets[0]!.cells['7:2']?.value).toBe('North'); expect(after.sheets[0]!.cells['7:3']?.formula).toBe('=1+1')
  expect(after.sheets[0]!.cells['7:3']?.metadata?.nativeFormula).toEqual({ type: 'array', formula: '=1+1' })
  expect(after.sheets[0]!.cells['11:2']?.value).toBe('tail'); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon'); await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click(); expect((await snapshot(page)).tables).toEqual(before.tables)
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
})

test('right-side editor formula grows a stable column and creates its calculated template without overwriting authored input', async ({ page }) => {
  await seedAutoExpandingTable(page); await selectAddress(page, 'F5')
  const before = await snapshot(page), depth = await historyState(page), grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('F2'); const editor = page.locator('.canvas-cell-input input'); await editor.fill('=1+2'); await editor.press('Enter')
  const after = await snapshot(page), table = after.tables![0]!
  expect(table.range.endCol).toBe(5); expect(table.columns.slice(0, 3).map(column => column.id)).toEqual(before.tables![0]!.columns.map(column => column.id))
  expect(after.sheets[0]!.cells['2:5']?.value).toBe(table.columns[3]!.name); expect(table.columns[3]!.formula).toBe('=1+2')
  for (const row of [3, 4, 5, 6]) expect(after.sheets[0]!.cells[`${row}:5`]?.formula).toBe('=1+2')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('native paste below a table freezes explicit blank cells and grows multiple rows in the same history transaction', async ({ page }) => {
  await seedAutoExpandingTable(page); await selectAddress(page, 'C8')
  const depth = await historyState(page); await pasteGridText(page, 'North\t\nSouth\t')
  await expect.poll(async () => (await snapshot(page)).tables![0]!.range.endRow).toBe(8)
  const after = await snapshot(page)
  expect(after.sheets[0]!.cells['7:2']?.value).toBe('North'); expect(after.sheets[0]!.cells['8:2']?.value).toBe('South')
  expect(after.sheets[0]!.cells['7:3']?.formula ?? null).toBeNull(); expect(after.sheets[0]!.cells['8:3']?.formula ?? null).toBeNull()
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('editing the last table data cell and Tab append input plus totals/tail movement once, then undo restores the old selection', async ({ page }) => {
  await seedAutoExpandingTable(page, true); await selectAddress(page, 'E7')
  const before = await snapshot(page), depth = await historyState(page), grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('F2'); const editor = page.locator('.canvas-cell-input input'); await editor.fill('new final value'); await editor.press('Tab')
  await expect(page.getByRole('textbox', { name: '名称框', exact: true })).toHaveValue('C8')
  const after = await snapshot(page)
  expect(after.tables![0]!.range.endRow).toBe(8); expect(after.sheets[0]!.cells['6:4']?.value).toBe('new final value'); expect(after.sheets[0]!.cells['8:2']?.value).toBe('TOTAL')
  expect(after.sheets[0]!.cells['12:2']?.value).toBe('tail'); expect(after.sheets[0]!.cells['7:3']?.formula).toBe('=1+1')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon'); await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click(); expect((await snapshot(page)).tables).toEqual(before.tables)
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells); await expect(page.getByRole('textbox', { name: '名称框', exact: true })).toHaveValue('E7')
})

test('unmodified table Tab stays row-major and Shift Tab reverses without adding content history', async ({ page }) => {
  await seedAutoExpandingTable(page); await selectAddress(page, 'E4')
  const depth = await historyState(page), grid = page.getByRole('grid', { name: '工作表画布', exact: true }), name = page.getByRole('textbox', { name: '名称框', exact: true })
  await grid.press('Tab'); await expect(name).toHaveValue('C5'); expect((await historyState(page)).undo).toBe(depth.undo)
  await grid.press('Shift+Tab'); await expect(name).toHaveValue('E4'); expect((await historyState(page)).undo).toBe(depth.undo)
  await selectAddress(page, 'E7'); await grid.press('Tab'); await expect(name).toHaveValue('C8')
  expect((await snapshot(page)).tables![0]!.range.endRow).toBe(7); expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('Tab split-merge confirmation cancels with the editor draft intact and confirms input and append as one undo item', async ({ page }) => {
  await seedAutoExpandingTable(page, true, true); await selectAddress(page, 'E7')
  const before = await snapshot(page), depth = await historyState(page), grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  await grid.press('F2'); const editor = page.locator('.canvas-cell-input input'); await editor.fill('uncommitted Tab input'); await editor.press('Tab')
  const modal = page.getByRole('dialog', { name: '拆分合并并继续输入', exact: true }); await expect(modal).toBeVisible()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await modal.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(modal).toBeHidden()
  await expect(editor).toHaveValue('uncommitted Tab input'); await expect(editor).toBeFocused(); expect(await historyState(page)).toEqual(depth)
  await editor.press('Tab'); await modal.getByRole('button', { name: '确认拆分并继续', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page)
  expect(after.sheets[0]!.cells['6:4']?.value).toBe('uncommitted Tab input'); expect(after.sheets[0]!.mergedRanges).toEqual([])
  expect(after.tables![0]!.range.endRow).toBe(8); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await expect(page.getByRole('textbox', { name: '名称框', exact: true })).toHaveValue('C8')
})

// Deferred custom table-theme browser drafts; no browser is run during implementation.
test('custom table theme can be created and canceled without catalog or history changes, then saved as one transaction', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), depth = await historyState(page)
  let modal = await openTableConfig(page, '表格样式', '表格样式')
  await modal.getByRole('button', { name: '新建自定义表格主题', exact: true }).click()
  await expect(modal.locator('.ant-color-picker-trigger')).toHaveCount(4)
  await modal.getByRole('button', { name: /^取\s*消$/ }).click()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true }).getByRole('button', { name: '表格样式', exact: true }).click()
  modal = page.getByRole('dialog', { name: '表格样式', exact: true })
  await modal.getByRole('button', { name: '新建自定义表格主题', exact: true }).click()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page), custom = after.tables![0]!.styleName
  expect(custom).toBe('table-custom-1'); expect(after.rangeThemes?.[custom]?.headerRowStyle?.border?.top).toEqual({ style: 'thin', color: 'rgb(95,101,116)' })
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('custom table theme color controls persist changed header and automatic text contrast, with one undo restoring the old choice', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '表格样式', '表格样式')
  await modal.getByRole('button', { name: '新建自定义表格主题', exact: true }).click()
  await modal.locator('.ant-color-picker-trigger[aria-label="标题行颜色"]').click()
  const hex = page.locator('.ant-color-picker-hex-input:visible input, input.ant-color-picker-hex-input:visible')
  await hex.fill('123456'); await hex.press('Enter'); await modal.getByText('已保存', { exact: false }).click()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page), definition = after.rangeThemes?.[after.tables![0]!.styleName]
  expect(definition?.headerRowStyle?.fill?.toLowerCase()).toBe('#123456'); expect(definition?.headerRowStyle?.font?.color).toBe('#ffffff')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon'); await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click(); expect((await snapshot(page)).tables).toEqual(before.tables)
  expect((await snapshot(page)).rangeThemes).toEqual(before.rangeThemes)
})

test('deleting a custom table theme uses a default fallback and a single undo restores the saved definition', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    await officeAPI.getActiveWorkbook()!.getActiveSheet()!.addTableTheme('orders', { name: 'table-custom-1', headerRowStyle: { bg: { rgb: '#123456' } } })
  })
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '表格样式', '表格样式')
  await modal.getByRole('button', { name: '删除此自定义主题', exact: true }).click()
  await expect(modal.getByRole('status')).toContainText('相关表格切换')
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page)
  expect(after.rangeThemes?.['table-custom-1']).toBeUndefined(); expect(after.tables![0]!.styleName).toBe('table-default-0')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon'); await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).rangeThemes).toEqual(before.rangeThemes); expect((await snapshot(page)).tables).toEqual(before.tables)
})

test('table theme dialog exposes the fixed eleven-custom limit while retaining selection and deletion', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    for (let index = 1; index <= 11; index++) await sheet.addTableTheme('orders', { name: `table-custom-${index}`, firstRowStyle: { bg: { rgb: '#ffffff' } } })
  })
  const modal = await openTableConfig(page, '表格样式', '表格样式')
  await expect(modal.getByRole('button', { name: '新建自定义表格主题', exact: true })).toBeDisabled()
  await expect(modal.getByRole('button', { name: '删除此自定义主题', exact: true })).toBeEnabled()
  await option(page, modal.getByRole('combobox', { name: '表格样式', exact: true }), 'table-custom-1')
  await expect(modal.locator('.ant-color-picker-trigger')).toHaveCount(4)
})

// Deferred table-conversion browser drafts; conversion is separate from fixed table deletion.
test('converting a table cancels untouched, then preserves data/totals/formatting and changes structured references with one undo', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('J1').setFormula('=SUM(Orders[Sales])')
  })
  await calculationSettled(page)
  const before = await snapshot(page), depth = await historyState(page)
  let modal = await openTableConfig(page, '转换为普通区域', '将表格转换为普通区域')
  await modal.getByRole('button', { name: /^取\s*消$/ }).click()
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true }).getByRole('button', { name: '转换为普通区域', exact: true }).click()
  modal = page.getByRole('dialog', { name: '将表格转换为普通区域', exact: true })
  await modal.getByRole('button', { name: '确认转换为普通区域', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page)
  expect(after.tables).toEqual([]); expect(after.sheets[0]!.cells['0:9']?.formula).toContain('$D$4:$D$7')
  expect(after.sheets[0]!.cells['0:9']?.formula).not.toContain('Orders[')
  for (const key of ['2:2', '3:3', '7:3']) expect(after.sheets[0]!.cells[key]?.value).toBe(before.sheets[0]!.cells[key]?.value)
  expect(after.sheets[0]!.cells['2:2']?.authoredStyle?.fill).toBeTruthy(); expect(after.sheets[0]!.cells['3:3']?.authoredStyle).toBeTruthy()
  await expect(page.locator('[data-filter-table="orders"]')).toHaveCount(0); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon'); await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).tables).toEqual(before.tables); expect((await snapshot(page)).sheets[0]!.cells['0:9']?.formula).toBe('=SUM(Orders[Sales])')
})

test('unprojected native table styles produce a real conversion error and keep all table resources and history', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = officeAPI.getActiveWorkbook()!.save(), table = saved.tables![0]!
    table.styleName = 'NativeUnknown'; table.nativeStyleSource = { styleXml: '<tableStyle name="NativeUnknown"/>', differentialFormatsXml: [] }
    officeAPI.createWorkbook({ ...saved, id: 'toolbar-native-convert' })
  })
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '转换为普通区域', '将表格转换为普通区域')
  await modal.getByRole('button', { name: '确认转换为普通区域', exact: true }).click()
  await expect(modal.getByRole('alert')).toContainText('保留原表格')
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
})

test('table conversion obeys final dependent-cell permissions rather than removing a protected formula owner', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!; sheet.getRange('J1').setFormula('=SUM(Orders[Sales])')
    const saved = book.save(); saved.sheets[0]!.rangeProtectionRules = [{ id: 'dependent', permissionId: 'dependent', ownerUserId: 'owner', allowedUserIds: [],
      editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 0, endRow: 0, startCol: 9, endCol: 9 }] }]
    officeAPI.createWorkbook({ ...saved, id: 'toolbar-protected-convert' })
  })
  await calculationSettled(page)
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '转换为普通区域', '将表格转换为普通区域')
  await modal.getByRole('button', { name: '确认转换为普通区域', exact: true }).click()
  await expect(modal.getByRole('alert')).toContainText(/保护|权限/)
  expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
})

// Deferred fixed public-table API coverage; existing Canvas controls consume the same model.
test('public table creation applies configured captions, calculated arrays, filters and theme with one undo and real header controls', async ({ page }) => {
  await seed(page)
  const before = await snapshot(page), depth = await historyState(page)
  const info = await evaluateWorkbench(page, async ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!, E = officeAPI.Enum
    const id = await book.addTable(sheet.getSheetId(), 'Orders', { startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 }, 'public-orders', {
      tableStyleId: 'table-default-3', columns: [{ id: 'region', displayName: '地区', showFilterButton: false }, { id: 'sales', displayName: '销售', dataType: 'number' },
        { id: 'double', displayName: '倍数', formula: '[@销售]*2', formulaIsArray: true }],
      filters: [undefined, { filterType: E.TableColumnFilterTypeEnum.condition, filterInfo: { conditionType: E.TableConditionTypeEnum.Number,
        compareType: E.TableNumberCompareTypeEnum.GreaterThan, expectedValue: 20 } }],
    })
    if (!id) throw new Error('Public table was not created')
    await book.waitForCalculation()
    return { info: book.getTableInfo(id), cell: sheet.getTableByCell(3, 2), tables: sheet.getSubTableInfos() }
  })
  const after = await snapshot(page)
  expect(info.info?.range).toEqual({ startRow: 0, endRow: 4, startColumn: 0, endColumn: 2 }); expect(info.cell?.id).toBe('public-orders'); expect(info.tables).toHaveLength(1)
  expect(after.tables![0]!.styleName).toBe('table-default-3'); expect(after.tables![0]!.autoFilter?.filteredRows).toEqual([1, 2])
  expect(after.sheets[0]!.cells['0:2']?.value).toBe('倍数'); expect(after.sheets[0]!.cells['3:2']?.value).toBe(60)
  expect(after.sheets[0]!.cells['3:2']?.metadata?.nativeFormula).toMatchObject({ type: 'array' })
  await expect(page.locator('[data-filter-table="public-orders"]')).toHaveCount(2); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon'); await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click(); expect((await snapshot(page)).tables).toEqual(before.tables)
  expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
})

test('headerless public table options preserve first-row data and fixed resetFilter changes rows without revealing hidden buttons', async ({ page }) => {
  await seed(page)
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    await sheet.addTable('RawData', { startRow: 1, endRow: 4, startColumn: 0, endColumn: 2 }, 'raw-table', { showHeader: false, showAutoFilter: false })
    await sheet.setTableFilter('raw-table', 0, { filterType: 'manual', values: ['东'] })
  })
  const filtered = await snapshot(page)
  expect(filtered.tables![0]!.showHeaderRow).toBe(false); expect(filtered.tables![0]!.autoFilter?.filteredRows).toEqual([2, 4])
  expect(filtered.sheets[0]!.cells['1:0']?.value).toBe('东'); await expect(page.locator('[data-filter-table="raw-table"]')).toHaveCount(0)
  await evaluateWorkbench(page, async ({ officeAPI }) => {
    await officeAPI.getActiveWorkbook()!.getActiveSheet()!.resetFilter('raw-table', 0)
  })
  expect((await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([]); await expect(page.locator('[data-filter-table="raw-table"]')).toHaveCount(0)
})

// Deferred table-design drafts: real totals geometry, style switches and confirmation.
test('table design applies totals, aggregate and row/column style switches together, with real shifted tail and one undo', async ({ page }) => {
  await seedAutoExpandingTable(page)
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).check()
  await modal.getByRole('checkbox', { name: '强调表格首列', exact: true }).check()
  await modal.getByRole('checkbox', { name: '表格交替行底纹', exact: true }).uncheck()
  await modal.getByRole('checkbox', { name: '表格交替列底纹', exact: true }).check()
  await option(page, modal.getByRole('combobox', { name: '汇总字段', exact: true }), 'Sales')
  await option(page, modal.getByRole('combobox', { name: '汇总方式', exact: true }), '求和')
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page), table = after.tables![0]!
  expect(table.showTotalsRow).toBe(true); expect(table.range.endRow).toBe(7); expect(table.showFirstColumn).toBe(true)
  expect(table.showRowStripes).toBe(false); expect(table.showColumnStripes).toBe(true)
  expect(after.sheets[0]!.cells['7:3']?.formula).toBe('=SUBTOTAL(109,Orders[Sales])'); expect(after.sheets[0]!.cells['12:2']?.value).toBe('tail')
  expect(after.sheets[0]!.cells['6:4']?.value).toBe(before.sheets[0]!.cells['6:4']?.value)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const ribbon = page.getByTestId('workbench-ribbon'); await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
  await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
  expect((await snapshot(page)).tables).toEqual(before.tables); expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
})

test('table design merge confirmation cancels without applying the draft and retry commits the same settings once', async ({ page }) => {
  await seedAutoExpandingTable(page, false, true)
  const before = await snapshot(page), depth = await historyState(page), modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).check()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click()
  const confirmation = page.getByRole('dialog', { name: '拆分合并并更新表格设计', exact: true })
  await expect(confirmation).toBeVisible(); expect(await snapshot(page)).toEqual(before); expect(await historyState(page)).toEqual(depth)
  await confirmation.getByRole('button', { name: /^取\s*消$/ }).click(); await expect(confirmation).toBeHidden()
  await expect(modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true })).toBeChecked()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click()
  await confirmation.getByRole('button', { name: '确认拆分并继续', exact: true }).click(); await expect(modal).toBeHidden()
  const after = await snapshot(page)
  expect(after.tables![0]!.showTotalsRow).toBe(true); expect(after.sheets[0]!.mergedRanges).toEqual([]); expect((await historyState(page)).undo).toBe(depth.undo + 1)
})

test('custom totals use an actual one-cell array formula and a later hide/show restores the native marker', async ({ page }) => {
  await seedAutoExpandingTable(page)
  let modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).check()
  await option(page, modal.getByRole('combobox', { name: '汇总字段', exact: true }), 'Sales')
  await option(page, modal.getByRole('combobox', { name: '汇总方式', exact: true }), '自定义公式')
  await modal.getByRole('textbox', { name: '汇总公式', exact: true }).fill('=SUM(Orders[Sales])+1')
  await modal.getByRole('checkbox', { name: '汇总格使用单格数组公式', exact: true }).check()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  expect((await snapshot(page)).sheets[0]!.cells['7:3']?.metadata?.nativeFormula).toEqual({ type: 'array', formula: '=SUM(Orders[Sales])+1' })
  modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).uncheck()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  expect((await snapshot(page)).tables![0]!.columns[1]!.totalsRowFormulaIsArray).toBe(true)
  modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).check()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  expect((await snapshot(page)).sheets[0]!.cells['7:3']?.metadata?.nativeFormula).toEqual({ type: 'array', formula: '=SUM(Orders[Sales])+1' })
})

// Deferred hidden-footer author source coverage, separate from the initial design batch.
test('hiding a manually typed numeric footer stores its current author cell and showing restores the number through the existing settings UI', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), depth = await historyState(page)
  let modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).uncheck()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const hidden = await snapshot(page), table = hidden.tables![0]!, salesId = table.columns[1]!.id
  expect(table.showTotalsRow).toBe(false); expect(table.totalsRowSource?.columns[salesId]?.cell.value).toBe(100)
  expect(hidden.sheets[0]!.cells['7:3']?.value ?? null).toBeNull()
  modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).check()
  await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const shown = await snapshot(page)
  expect(shown.tables![0]!.totalsRowSource).toBeUndefined(); expect(shown.sheets[0]!.cells['7:3']?.value).toBe(100)
  expect(typeof shown.sheets[0]!.cells['7:3']?.value).toBe('number'); expect((await historyState(page)).undo).toBe(depth.undo + 2)
  expect(shown.sheets[0]!.cells['7:3']?.dataType).toBe(before.sheets[0]!.cells['7:3']?.dataType)
})

test('rich totals author formatting, link and extension metadata survive hide/show without being converted to a label', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = officeAPI.getActiveWorkbook()!.save(), cell = saved.sheets[0]!.cells['7:3']!
    cell.value = null; cell.richText = [{ text: 'Total', style: { bold: true, color: '#123456' } }, { text: ' sales', style: { italic: true } }]
    cell.authoredStyle = { fill: '#abcdef', border: { top: { style: 'double', color: '#123456' } } }; cell.hyperlink = 'https://example.test/sales'
    cell.metadata = { authorExtension: { source: 'team' } }; officeAPI.createWorkbook({ ...saved, id: 'rich-footer-source' })
  })
  const before = await snapshot(page)
  let modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).uncheck(); await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  modal = await openTableConfig(page, '表格设置', '表格设置')
  await modal.getByRole('checkbox', { name: '显示表格汇总行', exact: true }).check(); await modal.getByRole('button', { name: '应用表格配置', exact: true }).click(); await expect(modal).toBeHidden()
  const cell = (await snapshot(page)).sheets[0]!.cells['7:3']!
  expect(cell.richText).toEqual(before.sheets[0]!.cells['7:3']!.richText); expect(cell.authoredStyle).toEqual(before.sheets[0]!.cells['7:3']!.authoredStyle)
  expect(cell.hyperlink).toBe('https://example.test/sales'); expect(cell.metadata).toEqual({ authorExtension: { source: 'team' } })
})


test('table theme tiles show four source rows and defer the chosen style until Apply', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), depth = await historyState(page)
  const dialog = await openTableConfig(page, '表格样式', '表格样式')
  const gallery = dialog.getByRole('group', { name: '默认样式', exact: true })
  const green = gallery.getByRole('button', { name: '默认样式 2', exact: true })
  await expect(gallery.getByRole('button')).toHaveCount(6)
  await expect(green.locator('.table-theme-rows > span')).toHaveCount(4)
  await expect(green.locator('.table-theme-rows > span').first()).toHaveCSS('background-color', 'rgb(49, 196, 141)')
  await green.press('Enter')
  await expect(green).toHaveAttribute('aria-pressed', 'true')
  expect((await snapshot(page)).tables).toEqual(before.tables)
  expect((await historyState(page)).undo).toBe(depth.undo)
  await dialog.getByRole('button', { name: '应用表格配置', exact: true }).click()
  await expect(dialog).toBeHidden()
  expect((await snapshot(page)).tables![0]!.styleName).toBe('table-default-2')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})


test('table resize reports single-row and displaced header drafts before any command', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), modal = await openTableConfig(page, '调整表格范围', '调整表格范围')
  const input = modal.getByRole('textbox', { name: '新表格范围', exact: true })
  const apply = modal.getByRole('button', { name: '应用表格配置', exact: true })
  await input.fill('B3:D3')
  await expect(apply).toBeDisabled()
  await expect(modal.getByRole('alert')).toContainText('单独的一行')
  await input.fill('B4:D8')
  await expect(modal.getByRole('alert')).toContainText('起始行')
  await input.fill('B3:F9')
  await expect(apply).toBeEnabled()
  await expect(modal.getByRole('alert')).toHaveCount(0)
  expect((await historyState(page)).undo).toBe(depth.undo)
})

test('a corrected table name clears its error and submitting the trimmed original is a no-op', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), modal = await openTableConfig(page, '重命名表格', '重命名表格')
  const input = modal.getByRole('textbox', { name: '表格名称', exact: true })
  await input.fill('A1'); await input.press('Enter')
  await expect(modal.getByRole('alert')).toBeVisible()
  await input.fill(' Orders ')
  await expect(modal.getByRole('alert')).toHaveCount(0)
  await input.dispatchEvent('compositionstart'); await input.press('Enter')
  await expect(modal).toBeVisible()
  await input.dispatchEvent('compositionend'); await input.press('Enter')
  await expect(modal).toBeHidden()
  expect((await historyState(page)).undo).toBe(depth.undo)
})


test('calculated column actions use the current column and exclude header and totals from the overwrite count', async ({ page }) => {
  await seedStructuredTable(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await option(page, panel.getByRole('combobox', { name: '筛选字段', exact: true }), 'Sales')
  const formula = panel.getByRole('textbox', { name: '表格计算列公式' })
  const apply = panel.getByRole('button', { name: '应用到此表格列' })
  const stop = panel.getByRole('button', { name: '停止此列自动填充' })
  await expect(panel.getByText(/覆盖此列的 4 个数据单元格/)).toBeVisible()
  await expect(stop).toBeDisabled()
  await formula.fill('=1+1')
  await formula.dispatchEvent('compositionstart')
  await expect(apply).toBeDisabled()
  await formula.dispatchEvent('compositionend')
  const before = await historyState(page)
  await apply.click()
  await expect(stop).toBeEnabled()
  await expect(panel.getByText('列设置已应用', { exact: true })).toBeVisible()
  await formula.fill('=3+3')
  await expect(panel.getByText('列设置已应用', { exact: true })).toBeHidden()
  await stop.click()
  await expect(stop).toBeDisabled()
  expect((await snapshot(page)).sheets[0]!.cells['3:3']?.formula).toBe('=1+1')
  expect((await historyState(page)).undo).toBe(before.undo + 2)
})


test('table record search keeps off-search rows and an absent excluded member until explicit select all', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getTableById('orders')!.setFilterCriteria(0, {
      kind: 'values', selectedItems: ['North'], selectionMode: 'exclude',
      recordSelection: { mode: 'exclude', values: [{ type: 'string', value: 'North' }] },
    })
  })
  const before = await snapshot(page), depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  const search = panel.getByRole('textbox', { name: '搜索筛选值' })
  await search.fill('eAs')
  await panel.getByRole('button', { name: '全不选', exact: true }).click()
  await expect(panel.getByText('2 / 4 行', { exact: true })).toBeVisible()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  const table = (await snapshot(page)).tables![0]!
  expect(table.autoFilter?.filteredRows).toEqual([3, 5])
  expect(table.autoFilter?.columns[2]).toMatchObject({ recordSelection: { mode: 'exclude', values: [
    { type: 'string', value: 'North' }, { type: 'string', value: 'East' },
  ] } })
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await search.fill('')
  await panel.getByRole('button', { name: /^全\s*选$/ }).click()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  expect((await snapshot(page)).tables![0]!.autoFilter?.columns[2]).toBeUndefined()
  expect((await snapshot(page)).sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
})


test('table palettes hide single colors and applying text clears multiple checked fills', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('C4').setBackground('#ff0000')
    sheet.getRange('C5').setBackground('#00ff00')
    sheet.getRange('C6').setFontColor('#0000ff')
  })
  const before = await snapshot(page), depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await option(page, panel.getByRole('combobox', { name: '筛选方式' }), '按颜色筛选')
  const red = panel.getByRole('button', { name: '单元格填充颜色 #ff0000' })
  const green = panel.getByRole('button', { name: '单元格填充颜色 #00ff00' })
  await red.click(); await green.press('Space')
  await expect(red).toHaveAttribute('aria-pressed', 'true')
  await expect(green).toHaveAttribute('aria-pressed', 'true')
  await panel.getByRole('button', { name: '单元格文本颜色 #0000ff' }).click()
  await expect(red).toHaveAttribute('aria-pressed', 'false')
  await expect(green).toHaveAttribute('aria-pressed', 'false')
  expect(await snapshot(page)).toEqual(before)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  const after = await snapshot(page)
  expect(after.tables![0]!.autoFilter?.columns[2]).toEqual({ kind: 'color', cellTextColors: ['#0000ff'] })
  expect(after.tables![0]!.autoFilter?.filteredRows).toEqual([3, 4, 6])
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await option(page, panel.getByRole('combobox', { name: '筛选字段' }), 'Sales')
  await option(page, panel.getByRole('combobox', { name: '筛选方式' }), '按颜色筛选')
  await expect(panel.getByText('此列仅包含一种颜色')).toBeVisible()
})

for (const direction of ['ascending', 'descending'] as const) {
  test(`table header ${direction} uses current field and leaves unsaved filter changes out of history`, async ({ page }) => {
    await seedStructuredTable(page)
    const before = await snapshot(page), depth = await historyState(page)
    await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
    const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
    await option(page, panel.getByRole('combobox', { name: '筛选字段' }), 'Sales')
    await panel.getByRole('button', { name: '全不选', exact: true }).click()
    await panel.getByRole('group', { name: '按当前筛选字段排序' }).getByRole('button', {
      name: direction === 'ascending' ? /^升\s*序$/ : /^降\s*序$/,
    }).click()
    await expect(panel).toBeHidden()
    const sorted = await snapshot(page)
    expect(sorted.tables![0]!.sortInfo?.criteria).toEqual([{ columnId: before.tables![0]!.columns[1]!.id, direction }])
    expect(sorted.tables![0]!.autoFilter?.columns).toEqual(before.tables![0]!.autoFilter?.columns)
    expect([3, 4, 5, 6].map(row => sorted.sheets[0]!.cells[`${row}:4`]?.value)).toEqual(
      direction === 'ascending' ? ['b', 'c', 'a', 'd'] : ['d', 'a', 'c', 'b'])
    expect(sorted.sheets[0]!.cells['7:3']).toEqual(before.sheets[0]!.cells['7:3'])
    expect((await historyState(page)).undo).toBe(depth.undo + 1)
    const ribbon = page.getByTestId('workbench-ribbon')
    await ribbon.getByRole('tab', { name: '开始', exact: true }).click()
    await ribbon.getByRole('button', { name: /^撤\s*销$/ }).click()
    expect((await snapshot(page)).tables![0]!.sortInfo).toEqual(before.tables![0]!.sortInfo)
    expect((await snapshot(page)).sheets[0]!.cells).toEqual(before.sheets[0]!.cells)
  })
}


test('table header ignores secondary clicks and cancels pending activation across workbook replacement', async ({ page }) => {
  await seedStructuredTable(page)
  const trigger = page.locator('[data-filter-table="orders"][data-filter-column="2"]')
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await trigger.click({ button: 'right' })
  await page.waitForTimeout(250)
  await expect(panel).toBeHidden()
  await trigger.dispatchEvent('pointerdown', { button: 0, pointerType: 'mouse' })
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.createWorkbook({ ...officeAPI.getActiveWorkbook()!.save(), id: 'toolbar-table-replacement' })
  })
  await page.waitForTimeout(250)
  await expect(panel).toBeHidden()
  await trigger.press('Enter')
  await expect(panel).toBeVisible()
  await expect(panel.getByRole('combobox', { name: '筛选字段' })).toBeVisible()
  await panel.locator('.ant-modal-close').click()
  await expect(panel).toBeHidden()
})


test('table manual search clears checks on entry and restores all on clear without editing until apply', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  const search = panel.getByRole('textbox', { name: '搜索筛选值' })
  const group = panel.getByRole('group', { name: '表格筛选成员' })
  await search.fill('weS')
  await expect(group.getByRole('checkbox', { name: 'West' })).not.toBeChecked()
  await expect(group.getByRole('checkbox', { name: 'East' })).toHaveCount(0)
  await group.getByRole('checkbox', { name: '全选' }).check()
  await expect(panel.getByText('2 / 4 行', { exact: true })).toBeVisible()
  expect(await historyState(page)).toEqual(depth)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  expect((await snapshot(page)).tables![0]!.autoFilter?.columns[2]).toEqual({ kind: 'values', comparison: 'tableText', selectedItems: ['West'] })
  await expect(group.getByRole('checkbox', { name: '全选' })).toHaveJSProperty('indeterminate', true)
  await search.fill('East'); await search.fill('')
  await expect(group.getByRole('checkbox', { name: '全选' })).toBeChecked()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  expect((await snapshot(page)).tables![0]!.autoFilter?.columns[2]).toBeUndefined()
})


test('editing legacy scalar exclusions from a table header keeps absent values and outside-search checks', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    officeAPI.getActiveWorkbook()!.getActiveSheet()!.getTableById('orders')!.setFilterCriteria(0,
      { kind: 'values', selectionMode: 'exclude', selectedItems: ['South'] })
  })
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await panel.getByRole('textbox', { name: '搜索筛选值' }).fill('East')
  await panel.getByRole('checkbox', { name: 'East', exact: true }).uncheck()
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  const result = (await snapshot(page)).tables![0]!.autoFilter
  expect(result?.columns[2]).toEqual({ kind: 'values', selectionMode: 'exclude', selectedItems: ['South', 'East'] })
  expect(result?.filteredRows).toEqual([3, 5])
})


test('table number drafts keep the latest finite operand during incomplete exponents', async ({ page }) => {
  await seedStructuredTable(page)
  const panel = await openStructuredCondition(page), before = await historyState(page)
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 类型' }), '数字')
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 比较' }), '大于')
  const input = panel.getByRole('textbox', { name: '表格条件 1 数值' })
  await input.fill('2e1'); await input.fill('2e-')
  await expect(input).toHaveAttribute('aria-invalid', 'true')
  await input.press('Tab'); await expect(input).toHaveValue('20')
  expect(await historyState(page)).toEqual(before)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  expect((await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([4, 5])
})

test('quarter and month selectors write concrete conditions and restore the saved period', async ({ page }) => {
  await seedStructuredTable(page)
  const panel = await openStructuredCondition(page)
  await option(page, panel.getByRole('combobox', { name: '表格条件 1 类型' }), '日期')
  const compare = panel.getByRole('combobox', { name: '表格条件 1 比较' })
  await chooseAntSelect(page, compare, '按季度')
  await expect(panel.getByText('第一季度', { exact: true })).toBeVisible()
  await chooseAntSelect(page, compare, '按月份')
  await chooseAntSelect(page, panel.getByRole('combobox', { name: '月份', exact: true }), '十二月')
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  expect((await snapshot(page)).tables![0]!.autoFilter?.columns[3]).toMatchObject({ filterInfo: { compareType: 'm12' } })
  await panel.locator('.ant-modal-close').click()
  const reopened = await openStructuredCondition(page)
  await expect(reopened.getByRole('combobox', { name: '月份', exact: true })).toBeVisible()
  await expect(reopened.getByText('十二月', { exact: true })).toBeVisible()
})


test('anchored table header follows the clipped viewport and cancel discards the draft', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), depth = await historyState(page)
  const button = page.locator('[data-filter-table="orders"][data-filter-column="2"]')
  const trigger = await button.boundingBox()
  await button.click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  await expect(panel).toBeVisible()
  await expect.poll(async () => Math.round((await panel.boundingBox())!.width)).toBe(400)
  await expect.poll(async () => Math.round((await panel.boundingBox())!.x)).toBe(Math.round(trigger!.x + trigger!.width + 6))
  await expect(panel.getByRole('button', { name: '清除此列条件' })).toBeDisabled()
  await panel.getByRole('checkbox', { name: 'West', exact: true }).uncheck()
  await page.setViewportSize({ width: 590, height: 520 })
  await expect.poll(async () => {
    const bounds = await panel.boundingBox()
    return !!bounds && bounds.x >= 8 && bounds.x + bounds.width <= 582 && bounds.y >= 8 && bounds.y + bounds.height <= 512
  }).toBe(true)
  await panel.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(panel).toBeHidden()
  expect(await historyState(page)).toEqual(depth)
  expect(await snapshot(page)).toEqual(before)
})


test('table popup confirms or clears once, and unchanged confirm closes without history', async ({ page }) => {
  await seedStructuredTable(page)
  const trigger = page.locator('[data-filter-table="orders"][data-filter-column="2"]')
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  const depth = await historyState(page)
  await trigger.click()
  await panel.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(panel).toBeHidden()
  expect(await historyState(page)).toEqual(depth)
  await trigger.click()
  await panel.getByRole('checkbox', { name: 'West', exact: true }).uncheck()
  await panel.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(panel).toBeHidden()
  expect((await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([4, 6])
  await trigger.click()
  await panel.getByRole('button', { name: '清除筛选', exact: true }).click()
  await expect(panel).toBeHidden()
  expect((await snapshot(page)).tables![0]!.autoFilter?.columns[2]).toBeUndefined()
  expect((await historyState(page)).undo).toBe(depth.undo + 2)
})

test('repeated table filter operations switch the field or toggle the current popup without applying drafts', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  const open = (col: number) => evaluateWorkbench(page, ({ officeAPI }, col) => {
    const book = officeAPI.getActiveWorkbook()!
    return officeAPI.executeCommandSync('sheet.operation.open-table-filter-panel', {
      unitId: book.getId(), sheetId: book.getActiveSheet()!.getSheetId(), tableId: 'orders', row: 2, col,
    })
  }, col)
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  expect(await open(2)).toBe(true)
  await panel.getByRole('checkbox', { name: 'West', exact: true }).uncheck()
  expect(await open(4)).toBe(true)
  await expect(panel.getByRole('checkbox', { name: 'a', exact: true })).toBeChecked()
  expect(await open(4)).toBe(true)
  await expect(panel).toBeHidden()
  expect(await historyState(page)).toEqual(depth)
})


test('table popup releases the canvas on outside press and protects the active dropdown', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), before = await snapshot(page)
  const region = page.locator('[data-filter-table="orders"][data-filter-column="2"]')
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选' })
  await region.click()
  await panel.getByRole('checkbox', { name: 'West', exact: true }).uncheck()
  await panel.locator('.ant-select').first().click()
  await page.locator('.ant-select-dropdown:visible .ant-select-item-option-selected').first().click()
  await expect(panel).toBeVisible()
  const bounds = await region.boundingBox()
  await page.mouse.click(bounds!.x - 30, bounds!.y + 30)
  await expect(panel).toBeHidden()
  expect((await snapshot(page)).tables![0]!.autoFilter).toEqual(before.tables![0]!.autoFilter)
  expect(await historyState(page)).toEqual(depth)
  await region.click()
  await expect(panel.getByRole('checkbox', { name: 'West', exact: true })).toBeChecked()
})

test('mouse presses on table headers hand the popup to another column and toggle it closed', async ({ page }) => {
  await seedStructuredTable(page)
  const region = page.locator('[data-filter-table="orders"][data-filter-column="2"]')
  const id = page.locator('[data-filter-table="orders"][data-filter-column="4"]')
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选' })
  await id.click()
  await expect(panel.getByRole('checkbox', { name: 'a', exact: true })).toBeVisible()
  await region.click()
  await expect(panel.getByRole('checkbox', { name: 'East', exact: true })).toBeVisible()
  await region.click()
  await expect(panel).toBeHidden()
})


test('Ctrl+A expands a table from its body through the worksheet and returns to the initial cell without history', async ({ page }) => {
  await seedStructuredTable(page)
  const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
  const address = page.getByRole('textbox', { name: '名称框', exact: true })
  await address.fill('D6'); await address.press('Enter'); await grid.focus()
  const read = () => evaluateWorkbench(page, ({ studio }) => studio.getSelectionState())
  const initial = await read(), history = await historyState(page)
  await grid.press('Control+a')
  await expect.poll(read).toMatchObject({ ranges: [{ startRow: 3, endRow: 7, startColumn: 2, endColumn: 4 }], primary: { row: 3, column: 2 } })
  await grid.press('Control+a')
  await expect.poll(read).toMatchObject({ ranges: [{ startRow: 2, endRow: 7, startColumn: 2, endColumn: 4 }], primary: { row: 2, column: 2 } })
  await grid.press('Control+a')
  await expect.poll(read).toMatchObject({ ranges: [{ startRow: 0, startColumn: 0 }] })
  await grid.press('Control+a')
  await expect.poll(read).toEqual(initial)
  expect(await historyState(page)).toEqual(history)
})


test('the table title menu renames its own table with no data panel and one undo entry', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), title = page.locator('[data-table-anchor="orders"]')
  await title.click()
  await page.getByRole('menuitem', { name: '重命名表格', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '重命名表格', exact: true })
  await expect(page.getByRole('dialog', { name: /排序与筛选/ })).toHaveCount(0)
  const name = dialog.getByRole('textbox', { name: '表格名称' })
  await expect(name).toHaveValue('Orders'); await name.fill('OrdersRenamed'); await name.press('Enter')
  await expect(dialog).toBeHidden(); await expect(title).toHaveText('OrdersRenamed')
  expect((await historyState(page)).undo).toEqual(depth.undo + 1)
  expect((await snapshot(page)).tables![0]!.name).toEqual('OrdersRenamed')
})

test('the insertion handle below the last record inserts once before the totals row', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  const name = page.getByRole('textbox', { name: '名称框', exact: true })
  await name.fill('D7'); await name.press('Enter')
  const point = await visibleCellPoint(page, 6, 3)
  await page.getByRole('grid', { name: '工作表画布' }).hover({ position: { x: point.x, y: point.y } })
  await page.locator('[data-table-insert-row="7"]').click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.range.endRow).toBe(8)
  expect((await snapshot(page)).sheets[0]!.cells['8:2']?.value).toBe('TOTAL')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})


test('table header context keeps column actions and omits the data-row action', async ({ page }) => {
  await seedStructuredTable(page)
  await selectAddress(page, 'C3:D3')
  const point = await visibleCellPoint(page, 2, 2)
  await page.getByRole('grid', { name: '工作表画布' }).click({ position: { x: point.x, y: point.y }, button: 'right' })
  await page.getByRole('menuitem', { name: '表格插入', exact: true }).hover()
  await expect(page.getByRole('menuitem', { name: '插入表格列', exact: true })).toBeVisible()
  await expect(page.getByRole('menuitem', { name: '插入表格行', exact: true })).toHaveCount(0)
  await page.getByRole('menuitem', { name: '表格删除', exact: true }).hover()
  await expect(page.getByRole('menuitem', { name: '删除表格行', exact: true })).toHaveCount(0)
  await page.getByRole('menuitem', { name: '删除表格列', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.columns.map(column => column.name)).toEqual(['ID'])
})


async function tableTitleMenu(page: Page, label: string) {
  await page.locator('[data-table-anchor="orders"]').click()
  await page.getByRole('menuitem', { name: label, exact: true }).click()
}

test('table resize selector keeps the original definition until confirmation, supports canvas picking, and closes unchanged without history', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), before = await snapshot(page)
  const dialog = page.getByRole('dialog', { name: '选择表格范围' })
  const address = dialog.getByRole('textbox', { name: '表格范围' })
  await tableTitleMenu(page, '更新表格范围')
  await expect(address).toHaveValue('C3:E8')
  await dialog.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(dialog).toBeHidden(); expect(await historyState(page)).toEqual(depth)
  await tableTitleMenu(page, '更新表格范围')
  const grid = await page.getByRole('grid', { name: '工作表画布' }).boundingBox()
  const a = await visibleCellPoint(page, 2, 2), b = await visibleCellPoint(page, 7, 3)
  await page.mouse.move(grid!.x + a.x, grid!.y + a.y); await page.mouse.down()
  await page.mouse.move(grid!.x + b.x, grid!.y + b.y, { steps: 6 }); await page.mouse.up()
  const helper = page.getByRole('dialog', { name: '选择一个数据范围', exact: true })
  await expect(helper.getByRole('textbox')).toHaveValue('C3:D8')
  await expect(address).toHaveValue('C3:E8')
  await helper.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(address).toHaveValue('C3:E8')
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  expect((await snapshot(page)).tables).toEqual(before.tables); expect(await historyState(page)).toEqual(depth)
  await tableTitleMenu(page, '更新表格范围')
  await address.fill('C4:E8'); await expect(dialog.getByText(/起始行相同/)).toBeVisible()
  await address.fill('C3:D8'); await address.press('Enter')
  await expect(dialog).toBeHidden()
  const after = await snapshot(page)
  expect(after.tables).toHaveLength(1); expect(after.tables![0]).toMatchObject({ id: 'orders', range: { startRow: 2, endRow: 7, startCol: 2, endCol: 3 } })
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})


test('the table theme drawer applies a gallery choice and custom changes immediately and stays open', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  await tableTitleMenu(page, '设置表格主题')
  const panel = page.getByRole('dialog', { name: '表格样式', exact: true })
  await expect(panel).toBeVisible()
  const preview = panel.locator('[data-table-theme][aria-pressed="false"]').first()
  const chosen = await preview.getAttribute('data-table-theme')
  await preview.click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.styleName).toBe(chosen)
  await expect(panel.locator(`[data-table-theme="${chosen}"]`)).toHaveAttribute('aria-pressed', 'true')
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  const gallery = panel.getByRole('group', { name: '自定义样式' })
  await expect(gallery.getByRole('button').first()).toHaveAccessibleName('设置表格主题')
  await gallery.getByRole('button', { name: '设置表格主题', exact: true }).click()
  expect(await panel.locator('[data-theme-section] > span').allTextContents()).toEqual(['页眉', '第一行', '第二行', '页脚'])
  const custom = panel.locator('[data-table-theme="table-custom-1"]')
  await expect(custom).toHaveAttribute('aria-pressed', 'true')
  await custom.hover(); await panel.getByRole('button', { name: '删除自定义样式 1' }).click()
  await expect(custom).toHaveCount(0)
  expect((await historyState(page)).undo).toBe(depth.undo + 3)
  await page.keyboard.press('Escape'); await expect(panel).toBeHidden()
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect.poll(async () => (await snapshot(page)).tables![0]!.styleName).toBe('table-custom-1')
})


test('the title rename dialog follows a title drag, ignores IME Enter and discards unchanged input', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  await tableTitleMenu(page, '重命名表格')
  const dialog = page.getByRole('dialog', { name: '重命名表格', exact: true })
  const input = dialog.getByRole('textbox', { name: '表格名称' })
  await expect(input).toBeFocused()
  await expect.poll(async () => (await dialog.boundingBox())?.width).toBeCloseTo(360, 0)
  const title = dialog.locator('.table-config-title'), rect = await title.boundingBox()
  await page.mouse.move(rect!.x + 8, rect!.y + 8); await page.mouse.down()
  await page.mouse.move(rect!.x + 46, rect!.y + 20, { steps: 4 }); await page.mouse.up()
  await expect.poll(async () => (await title.boundingBox())!.x).toBeCloseTo(rect!.x + 38, 0)
  await input.dispatchEvent('compositionstart'); await input.press('Enter')
  await expect(dialog).toBeVisible()
  await input.dispatchEvent('compositionend')
  await expect(dialog.getByRole('button', { name: /^确\s*认$/ })).toBeEnabled()
  await input.fill(' Orders '); await input.press('Enter')
  await expect(dialog).toBeHidden(); expect(await historyState(page)).toEqual(depth)
  await tableTitleMenu(page, '重命名表格')
  await expect.poll(async () => (await title.boundingBox())!.x).toBeCloseTo(rect!.x, 0)
})

test('table settings preserve per-column visibility while globally disabled and skip unchanged confirmation', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  await tableTitleMenu(page, '表格设置')
  const dialog = page.getByRole('dialog', { name: '表格设置', exact: true })
  await expect(dialog).toBeVisible()
  await expect.poll(async () => (await dialog.boundingBox())?.width).toBeCloseTo(400, 0)
  const all = dialog.getByRole('checkbox', { name: '显示筛选按钮', exact: true })
  const region = dialog.getByRole('checkbox', { name: 'Region', exact: true })
  const sales = dialog.getByRole('checkbox', { name: 'Sales', exact: true })
  await expect(region).toBeChecked(); await expect(sales).not.toBeChecked()
  await all.uncheck(); await expect(region).toBeDisabled(); await expect(sales).toBeDisabled()
  await all.check(); await expect(region).toBeChecked(); await expect(sales).not.toBeChecked()
  await dialog.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(dialog).toBeHidden(); expect(await historyState(page)).toEqual(depth)
  await tableTitleMenu(page, '表格设置'); await sales.check()
  await dialog.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(dialog).toBeHidden(); expect((await historyState(page)).undo).toBe(depth.undo + 1)
  expect((await snapshot(page)).tables![0]!.columns[1]!.showFilterButton).not.toBe(false)
})


test('table settings apply a column immediately and keep pending filter choices separate through cancellation', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), before = await snapshot(page)
  await tableTitleMenu(page, '表格设置')
  const dialog = page.getByRole('dialog', { name: '表格设置' })
  const column = dialog.getByRole('combobox', { name: '计算列', exact: true })
  const input = dialog.getByRole('textbox', { name: '计算列公式' })
  const apply = dialog.getByRole('button', { name: '应用到整列' })
  const stop = dialog.getByRole('button', { name: '停止自动填充' })
  const sales = dialog.getByRole('checkbox', { name: 'Sales', exact: true })
  await sales.check(); await expect(apply).toBeDisabled(); await expect(stop).toBeDisabled()
  await expect(dialog.getByText(/覆盖此列的 4 个数据单元格/)).toBeVisible()
  await option(page, column, 'Sales'); await input.fill('1+1')
  await input.dispatchEvent('compositionstart'); await expect(apply).toBeDisabled(); await input.dispatchEvent('compositionend')
  await apply.click(); await expect(dialog.getByRole('status')).toHaveText('列设置已应用')
  await calculationSettled(page); await expect(input).toHaveValue('=1+1'); await expect(stop).toBeEnabled()
  const after = await snapshot(page)
  for (const row of [3, 4, 5, 6]) expect(after.sheets[0]!.cells[`${row}:3`]?.formula).toBe('=1+1')
  for (const key of ['2:3', '7:3', '3:2', '3:4']) expect(after.sheets[0]!.cells[key]?.value).toBe(before.sheets[0]!.cells[key]?.value)
  await expect(sales).toBeChecked(); expect(after.tables![0]!.columns[1]!.showFilterButton).toBe(false)
  await option(page, column, 'ID'); await expect(input).toHaveValue(''); await expect(stop).toBeDisabled()
  await expect(dialog.getByText('列设置已应用')).toHaveCount(0)
  await option(page, column, 'Sales'); await expect(input).toHaveValue('=1+1')
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  expect((await snapshot(page)).tables).toEqual(after.tables)
  await tableTitleMenu(page, '表格设置'); await expect(sales).not.toBeChecked()
  await option(page, column, 'Sales'); await stop.click(); await expect(input).toHaveValue(''); await expect(stop).toBeDisabled()
  await expect(dialog).toBeVisible(); expect((await snapshot(page)).sheets[0]!.cells).toEqual(after.sheets[0]!.cells)
  await sales.check(); await dialog.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(dialog).toBeHidden(); expect((await historyState(page)).undo).toBe(depth.undo + 3)
  const undo = page.getByTestId('workbench-ribbon').getByRole('button', { name: /^撤\s*销$/ })
  await undo.click(); expect((await snapshot(page)).tables![0]!.columns[1]!.showFilterButton).toBe(false)
  await undo.click(); expect((await snapshot(page)).tables).toEqual(after.tables)
  await undo.click(); expect((await snapshot(page)).tables).toEqual(before.tables)
})

test('title menu deletes the definition directly, keeps cell values and restores the header controls on undo', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page), before = await snapshot(page)
  await tableTitleMenu(page, '删除表格')
  await expect(page.getByRole('dialog', { name: /删除表格/ })).toHaveCount(0)
  await expect(page.locator('[data-table-anchor="orders"]')).toHaveCount(0)
  await expect(page.locator('[data-filter-table="orders"]')).toHaveCount(0)
  const after = await snapshot(page)
  expect(after.tables).toEqual([]); expect(after.sheets[0]!.autoFilter).toEqual(before.sheets[0]!.autoFilter)
  for (const key of ['2:2', '3:3', '7:3']) expect(after.sheets[0]!.cells[key]?.value).toBe(before.sheets[0]!.cells[key]?.value)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
  await page.getByTestId('workbench-ribbon').getByRole('button', { name: /^撤\s*销$/ }).click()
  await expect(page.locator('[data-table-anchor="orders"]')).toBeVisible()
  await expect(page.locator('[data-filter-table="orders"][data-filter-column="2"]')).toBeVisible()
  expect((await snapshot(page)).tables).toEqual(before.tables)
})


test('table resize helper accepts one corrected reference and commits without another parent confirmation', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  await tableTitleMenu(page, '更新表格范围')
  const parent = page.getByRole('dialog', { name: '选择表格范围', exact: true })
  await parent.locator('button[aria-pressed]').click()
  const helper = page.getByRole('dialog', { name: '选择一个数据范围', exact: true })
  await helper.getByRole('textbox').fill('C4:D8'); await helper.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(helper.getByText(/起始行相同/)).toBeVisible(); expect(await historyState(page)).toEqual(depth)
  await helper.getByRole('textbox').fill('C3:D8'); await helper.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(helper).toBeHidden(); await expect(parent).toBeHidden()
  expect((await snapshot(page)).tables![0]!.range.endCol).toBe(3)
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})


test('table context opens the same settings form as the title menu without changing selection or history', async ({ page }) => {
  await seedStructuredTable(page); await selectAddress(page, 'D4')
  const point = await visibleCellPoint(page, 3, 3), depth = await historyState(page)
  await page.getByRole('grid', { name: '工作表画布' }).click({ button: 'right', position: { x: point.x, y: point.y } })
  await page.getByRole('menuitem', { name: '表格设置', exact: true }).click()
  const settings = page.getByRole('dialog', { name: '表格设置', exact: true })
  await expect(settings.getByRole('button', { name: '应用到整列' })).toBeDisabled()
  await expect(settings.getByRole('checkbox', { name: 'Sales' })).not.toBeChecked()
  await expect(page.getByRole('dialog', { name: /排序与筛选/ })).toHaveCount(0)
  await settings.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(page.getByRole('textbox', { name: '名称框', exact: true })).toHaveValue('D4')
  expect(await historyState(page)).toEqual(depth)
})


test('table header places column, sort and filter actions before advanced settings and preserves the condition draft', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), history = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选', exact: true })
  const actions = panel.getByRole('group', { name: '表格列操作' }).getByRole('button')
  await expect(actions).toHaveText(['向左插入 1 个表格列', '向右插入 1 个表格列', '删除表格列'])
  await actions.last().focus()
  await page.keyboard.press('Tab')
  await expect(panel.getByRole('button', { name: /^升\s*序$/ })).toBeFocused()
  await page.keyboard.press('Tab')
  await expect(panel.getByRole('button', { name: /^降\s*序$/ })).toBeFocused()
  const tabs = panel.locator('[aria-label="表格筛选方式"]')
  await expect(tabs.getByRole('radio')).toHaveCount(3)
  await tabs.getByText('按颜色', { exact: true }).click()
  await expect(panel.locator('.table-filter-colors')).toBeVisible()
  await tabs.getByText('按条件', { exact: true }).click()
  await option(page, panel.getByRole('combobox', { name: '筛选方式', exact: true }), '按条件筛选')
  await panel.getByRole('textbox', { name: '筛选比较值', exact: true }).fill('draft')
  await tabs.getByText('按值', { exact: true }).click()
  await expect(panel.getByRole('textbox', { name: '搜索筛选值' })).toBeVisible()
  await tabs.getByText('按条件', { exact: true }).click()
  await expect(panel.getByRole('textbox', { name: '筛选比较值', exact: true })).toHaveValue('draft')
  await panel.getByRole('button', { name: /^取\s*消$/ }).click()
  expect(await snapshot(page)).toEqual(before)
  expect(await historyState(page)).toEqual(history)
})


test('table member search takes focus and resets its viewport query without losing checked keys on tab changes', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await historyState(page)
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选' })
  const input = panel.getByRole('textbox', { name: '搜索筛选值' })
  const group = panel.getByRole('group', { name: '表格筛选成员' })
  await expect(input).toBeFocused()
  await expect(group.getByText('(4/4)')).toBeVisible()
  await input.fill('east')
  await expect(group.getByText('(0/1)')).toBeVisible()
  await group.getByRole('checkbox', { name: 'East' }).check()
  await panel.getByText('按颜色', { exact: true }).click()
  await panel.getByText('按值', { exact: true }).click()
  await expect(input).toHaveValue('')
  await expect(group.getByText('(2/4)')).toBeVisible()
  await expect(group.getByRole('checkbox', { name: 'West' })).not.toBeChecked()
  await input.fill('not present')
  await expect(group.getByRole('checkbox', { name: '全选' })).toBeDisabled()
  expect(await historyState(page)).toEqual(before)
})

test('table member scrolling exposes later matches and selection covers members beyond the rendered chunk', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const book = officeAPI.getActiveWorkbook()!, sheet = book.getActiveSheet()!
    sheet.getRange('C4:C48').setValues(Array.from({ length: 45 }, (_, index) => [`R${String(index + 1).padStart(2, '0')}`]))
    const saved = book.save()
    saved.tables![0]!.range.endRow = 48
    officeAPI.createWorkbook({ ...saved, id: 'long-table-filter-list' })
  })
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选' })
  const group = panel.getByRole('group', { name: '表格筛选成员' })
  await expect(group.getByText('(45/45)')).toBeVisible()
  await group.getByRole('checkbox', { name: '全选' }).uncheck()
  for (const member of ['R21', 'R45']) {
    await group.evaluate(node => { node.scrollTop = node.scrollHeight })
    await expect(group.getByRole('checkbox', { name: member })).not.toBeChecked()
  }
  await group.getByRole('checkbox', { name: 'R45' }).check()
  await expect(group.getByText('(1/45)')).toBeAttached()
  await panel.getByRole('textbox', { name: '搜索筛选值' }).fill('R01')
  await expect.poll(() => group.evaluate(node => node.scrollTop)).toBe(0)
  await expect(group.getByRole('checkbox', { name: 'R45' })).toHaveCount(0)
})


test('table header cascades switch operand families without dismissing the floating panel', async ({ page }) => {
  await seedStructuredTable(page)
  const panel = await openStructuredCondition(page), before = await historyState(page)
  const selector = panel.locator('.table-condition-compact .ant-cascader').first()
  const choose = async (family: string, operator: string) => {
    await selector.click()
    const menu = page.locator('.ant-cascader-dropdown:visible')
    await menu.getByText(family, { exact: true }).click()
    await menu.getByText(operator, { exact: true }).click()
    await expect(panel).toBeVisible()
  }
  await choose('日期', '介于')
  const dates = panel.locator('.ant-picker-range input')
  await expect(dates).toHaveCount(2)
  await expect(dates.last()).toHaveValue(await dates.first().inputValue())
  await choose('日期', '按月份')
  await expect(dates).toHaveCount(0)
  await expect(panel.getByText('一月', { exact: true })).toBeVisible()
  await choose('数字', '介于')
  await panel.getByRole('textbox', { name: '表格条件 1 数值', exact: true }).fill('20')
  await panel.getByRole('textbox', { name: '表格条件 1 结束数值', exact: true }).fill('30')
  expect(await historyState(page)).toEqual(before)
  await panel.getByRole('button', { name: /^确\s*认$/ }).click()
  await expect(panel).toBeHidden()
  expect((await snapshot(page)).tables![0]!.autoFilter?.filteredRows).toEqual([4, 6])
  expect((await historyState(page)).undo).toBe(before.undo + 1)
})


test('a scrolled-out table anchor suspends its popup and returning restores the committed column', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await snapshot(page), history = await historyState(page)
  const scroll = page.locator('.excel-workbench .canvas-scroll')
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选' })
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  await panel.getByRole('checkbox', { name: 'West' }).uncheck()
  await scroll.evaluate(node => { node.scrollTop = 360 })
  await expect(panel).toBeHidden()
  await expect(page.locator('.ant-modal-mask:visible')).toHaveCount(0)
  await scroll.evaluate(node => { node.scrollTop = 0 })
  await expect(panel).toBeVisible()
  await expect(panel.getByRole('checkbox', { name: 'West' })).toBeChecked()
  await scroll.evaluate(node => { node.scrollTop = 360 })
  await expect(panel).toBeHidden()
  await scroll.click({ position: { x: 190, y: 120 } })
  await scroll.evaluate(node => { node.scrollTop = 0 })
  await expect(panel).toBeHidden()
  expect((await snapshot(page)).tables).toEqual(before.tables)
  expect(await historyState(page)).toEqual(history)
})

test('frozen table header keeps its popup attached through horizontal and vertical scrolling', async ({ page }) => {
  await seedStructuredTable(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const saved = officeAPI.getActiveWorkbook()!.save()
    saved.sheets[0]!.frozenRows = 3
    saved.sheets[0]!.frozenCols = 3
    officeAPI.createWorkbook({ ...saved, id: 'table-popup-frozen-anchor' })
  })
  await page.locator('[data-filter-table="orders"][data-filter-column="2"]').click()
  const panel = page.getByRole('dialog', { name: 'Orders · 排序与筛选' })
  await expect(panel).toBeVisible()
  await panel.getByRole('checkbox', { name: 'West' }).uncheck()
  const initial = await panel.boundingBox()
  await page.locator('.excel-workbench .canvas-scroll').evaluate(node => { node.scrollLeft = 600; node.scrollTop = 360 })
  await expect(panel).toBeVisible()
  await expect(panel.getByRole('checkbox', { name: 'West' })).not.toBeChecked()
  await expect.poll(async () => (await panel.boundingBox())?.x).toBe(initial!.x)
})

test('filter only replaces the draft and waits for explicit apply', async ({ page }) => {
  await seed(page)
  const panel = await open(page, '筛选'), history = await historyState(page), before = await snapshot(page)
  const east = panel.getByRole('checkbox', { name: '东', exact: true })
  await east.hover()
  await panel.getByRole('button', { name: '仅筛选 东', exact: true }).click()
  await expect(east).toBeChecked()
  await expect(panel.getByRole('checkbox', { name: '西', exact: true })).not.toBeChecked()
  expect(await snapshot(page)).toEqual(before)
  expect(await historyState(page)).toEqual(history)
  await panel.getByRole('button', { name: '应用筛选', exact: true }).click()
  await expect.poll(async () => (await snapshot(page)).sheets[0]!.autoFilter?.filteredRows).toEqual([2, 4])
  expect((await historyState(page)).undo).toBe(history.undo + 1)
})

test('custom sort priority cancels on Escape and moves whole rules with pointer and keyboard', async ({ page }) => {
  await seed(page)
  const panel = await open(page, '自定义排序'), history = await historyState(page)
  await panel.getByRole('button', { name: '添加排序条件', exact: true }).click()
  await option(page, panel.getByRole('combobox', { name: /排序方向 2/ }), '降序')
  const grips = panel.getByRole('button', { name: /^拖动排序条件/ }), rows = panel.locator('.data-sort-key')
  const drag = async () => {
    const first = (await grips.first().boundingBox())!, last = (await grips.last().boundingBox())!
    await page.mouse.move(last.x + 5, last.y + 5); await page.mouse.down()
    await page.mouse.move(first.x + 5, first.y + 5, { steps: 5 })
  }
  await drag(); await page.keyboard.press('Escape'); await page.mouse.up()
  await expect(rows.first()).toContainText('升序')
  await drag(); await page.mouse.up()
  await expect(rows.first()).toContainText('降序')
  await grips.first().press('ArrowDown'); await expect(grips.last()).toBeFocused()
  await expect(rows.last()).toContainText('降序')
  await grips.last().press('ArrowUp'); await expect(grips.first()).toBeFocused()
  expect(await historyState(page)).toEqual(history)
  await panel.getByRole('button', { name: '应用排序', exact: true }).click()
  await expect.poll(async () => {
    const cells = (await snapshot(page)).sheets[0]!.cells
    return [1, 2, 3, 4].map(row => cells[`${row}:2`]?.value)
  }).toEqual(['d', 'c', 'b', 'a'])
  expect((await historyState(page)).undo).toBe(history.undo + 1)
})

test('the IME accepting enter cannot commit a table resize in the range editor or its helper', async ({ page }) => {
  await seedStructuredTable(page)
  const depth = await historyState(page)
  await tableTitleMenu(page, '更新表格范围')
  const parent = page.getByRole('dialog', { name: '选择表格范围', exact: true })
  const helper = page.getByRole('dialog', { name: '选择一个数据范围', exact: true })
  for (const current of [parent, helper]) {
    if (current === helper) await parent.locator('button[aria-pressed]').click()
    const input = current.getByRole('textbox')
    await input.fill('C3:D8')
    await input.evaluate(node => {
      node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }))
      node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true }))
      node.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
      node.closest('form')!.dispatchEvent(new Event('submit', { bubbles: true, cancelable: true }))
    })
    await expect(current).toBeVisible()
    expect(await historyState(page)).toEqual(depth)
  }
  await helper.getByRole('textbox').press('Escape')
  await expect(parent).toBeVisible()
  await parent.getByRole('textbox').press('Enter')
  await expect(parent).toBeHidden()
  expect((await historyState(page)).undo).toBe(depth.undo + 1)
})


test('table rename rejects invalid references before dispatch and ignores the Enter ending composition', async ({ page }) => {
  await seedStructuredTable(page)
  const before = await historyState(page)
  await tableTitleMenu(page, '重命名表格')
  const dialog = page.getByRole('dialog', { name: '重命名表格', exact: true })
  const input = dialog.getByRole('textbox', { name: '表格名称' })
  await evaluateWorkbench(page, ({ studio }) => {
    const listener = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id !== 'sheet.command.set-table-config') return
      document.body.dataset.renameDispatched = String((event.params as { name?: string }).name)
      listener.dispose()
    })
  })
  for (const invalid of ['A1', 'R1C1', '  ']) {
    await input.fill(invalid)
    await input.press('Enter')
    await expect(dialog.getByRole('alert')).toBeVisible()
  }
  await input.fill(' 年度订单 ')
  await input.evaluate(el => {
    el.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }))
    el.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '订单' }))
    el.dispatchEvent(new KeyboardEvent('keydown', { bubbles: true, key: 'Enter', cancelable: true }))
  })
  await expect(dialog).toBeVisible()
  expect(await page.locator('body').getAttribute('data-rename-dispatched')).toBeNull()
  expect(await historyState(page)).toEqual(before)
  await expect(dialog.getByRole('button', { name: /^确\s*认$/ })).toBeEnabled()
  await input.press('Enter')
  await expect(dialog).toBeHidden()
  await expect(page.locator('body')).toHaveAttribute('data-rename-dispatched', '年度订单')
  expect((await snapshot(page)).tables![0]!.name).toBe('年度订单')
  expect((await historyState(page)).undo).toBe(before.undo + 1)
})
