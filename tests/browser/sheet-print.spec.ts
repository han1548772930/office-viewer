import { expect, test } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { readFile, writeFile } from 'node:fs/promises'
// Deferred actual Ant/Canvas/output contracts. The fixture intercepts only the
// final system dialog; page planning, fonts, Canvas and PNG encoding are real.
declare global { interface Window { sheetPrintFixture: {
  open(): Promise<boolean>; close(): void; print(): void; author(): unknown; runtime(): { layout: { scale: string } }; history(): number
  configure(value: Record<string, unknown>): void; captures(): Array<{ pages: Array<{ width: number; height: number; ink: number; cssWidth: string; cssHeight: string }>; shell: boolean; pageStyle: string }>
  screenshot(headers: boolean): string | false; clipboard(): Promise<boolean>; revoke(): void; pageGrid(): Promise<boolean>; appearance(dark: boolean): void; undo(): boolean
  nativeRoundtrip(): Promise<{ layouts: unknown; bytes: number[] }>; nativeFitLayouts(bytes: number[]): Promise<unknown>; finishPrint(): void
} } }
const fixtureURL = '/@fs/' + fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-print.html', import.meta.url)).replaceAll('\\', '/')
test.beforeEach(async ({ page }) => { await page.goto(fixtureURL); await page.waitForFunction(() => !!window.sheetPrintFixture) })
test('Ribbon print opens an actual Canvas preview with independent temporary preferences', async ({ page }) => {
  const before = await page.evaluate(() => ({ author: window.sheetPrintFixture.author(), history: window.sheetPrintFixture.history() }))
  await page.locator('[data-ribbon-item="sheet.menu.print"]').click(); await page.getByText('打印', { exact: true }).last().click()
  await expect(page.getByRole('dialog', { name: '打印设置' })).toBeVisible(); await expect(page.locator('.print-page-canvas canvas[data-render-backend]')).toBeVisible()
  await page.evaluate(() => window.sheetPrintFixture.configure({ scale: 'FitPage' }))
  await expect.poll(() => page.evaluate(() => window.sheetPrintFixture.runtime().layout.scale)).toBe('FitPage')
  expect(await page.evaluate(() => ({ author: window.sheetPrintFixture.author(), history: window.sheetPrintFixture.history() }))).toEqual(before)
  await page.getByRole('dialog', { name: '打印设置' }).getByRole('button', { name: /^取\s*消$/u }).click()
  await expect(page.getByRole('dialog', { name: '打印设置' })).toBeHidden()
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeFocused()
})
test('headless facade prints all real pages into an isolated frame and releases it after afterprint', async ({ page }) => {
  await page.evaluate(() => window.sheetPrintFixture.print()); await expect.poll(() => page.evaluate(() => window.sheetPrintFixture.captures().length)).toBe(1)
  const output = await page.evaluate(() => window.sheetPrintFixture.captures()[0]!)
  expect(output.shell).toBe(false); expect(output.pages).toHaveLength(6); expect(output.pages.every(page => page.ink > 0 && page.width === 480 && page.height === 400)).toBe(true)
  expect(output.pageStyle).toContain('size:240px 200px'); await expect(page.locator('iframe')).toHaveCount(0)
})
test('author page settings save as one undoable edit while the preview stays usable', async ({ page }) => {
  await page.evaluate(() => window.sheetPrintFixture.open()); const before = await page.evaluate(() => window.sheetPrintFixture.history())
  await page.evaluate(() => window.sheetPrintFixture.configure({ scale: 'FitPage' })); await expect(page.getByRole('button', { name: '保存页面设置', exact: true })).toBeEnabled()
  await page.getByRole('button', { name: '保存页面设置', exact: true }).click(); await expect.poll(() => page.evaluate(() => window.sheetPrintFixture.history())).toBe(before + 1)
  await expect(page.locator('.print-page-canvas canvas')).toBeVisible(); await page.evaluate(() => window.sheetPrintFixture.undo())
  await expect(page.getByRole('dialog', { name: '打印设置' })).toBeHidden()
})
test('author specifies two page axes and reopens the saved native XLSX settings', async ({ page }, testInfo) => {
  await page.goto(fixtureURL + '?twoFitSheets')
  await page.waitForFunction(() => !!window.sheetPrintFixture)
  await page.evaluate(() => window.sheetPrintFixture.open())
  const dialog = page.getByRole('dialog', { name: '打印设置' })
  const history = await page.evaluate(() => window.sheetPrintFixture.history())
  await dialog.getByRole('combobox', { name: '缩放', exact: true }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('指定页数', { exact: true }).click()
  for (const label of ['横向页数', '纵向页数']) {
    const count = dialog.getByRole('spinbutton', { name: new RegExp(`^${label}`) })
    await count.fill('2')
    await count.press('Tab')
    await expect(count).toHaveValue('2')
  }
  await expect(dialog.locator('.print-preview-toolbar').getByText('4 页', { exact: true })).toBeVisible()
  await expect(dialog.locator('.print-page-canvas canvas[data-render-backend]')).toBeVisible()
  expect(await page.evaluate(() => window.sheetPrintFixture.history())).toBe(history)
  await dialog.getByRole('button', { name: '保存页面设置', exact: true }).click()
  await expect.poll(() => page.evaluate(() => window.sheetPrintFixture.history())).toBe(history + 1)
  const expected = { sheets: { data: { layout: { scale: 'FitPages', fitToPages: { width: 2, height: 2 } } },
    peer: { layout: { scale: 'FitPages', fitToPages: { width: 4, height: 5 } } } } }
  expect(await page.evaluate(() => window.sheetPrintFixture.author())).toMatchObject(expected)
  const reopened = await page.evaluate(() => window.sheetPrintFixture.nativeRoundtrip())
  expect(reopened.layouts).toMatchObject({ 'Print Data': expected.sheets.data.layout, 'Print Peer': expected.sheets.peer.layout })
  await writeFile(testInfo.outputPath('exported-fit-pages.xlsx'), Uint8Array.from(reopened.bytes))
})
if (process.env.OFFICE_NATIVE_FIT_EXCEL_FILE) test('Excel resaves independent native fit axes for both worksheets', async ({ page }) => {
  const bytes = await readFile(process.env.OFFICE_NATIVE_FIT_EXCEL_FILE!)
  const layouts = await page.evaluate(bytes => window.sheetPrintFixture.nativeFitLayouts(bytes), [...bytes])
  expect(layouts).toMatchObject({ 'Print Data': { scale: 'FitPages', fitToPages: { width: 2, height: 2 } },
    'Print Peer': { scale: 'FitPages', fitToPages: { width: 4, height: 5 } } })
})
test('ignoring a broken native area makes a temporary printable preview and resets on reopen', async ({ page }) => {
  await page.goto(fixtureURL + '?invalidPrintArea')
  await page.waitForFunction(() => !!window.sheetPrintFixture)
  const author = () => page.evaluate(() => ({ settings: window.sheetPrintFixture.author(), history: window.sheetPrintFixture.history() }))
  const before = await author()
  await page.evaluate(() => window.sheetPrintFixture.open())
  const dialog = page.getByRole('dialog', { name: '打印设置' }), ignore = dialog.getByRole('checkbox', { name: '忽略打印区域' })
  await expect(dialog.getByRole('alert')).toContainText('SHEET_PRINT_NATIVE_DYNAMIC_AREA')
  await ignore.check()
  await expect(dialog.locator('.print-preview-toolbar').getByText('6 页', { exact: true })).toBeVisible()
  await expect(dialog.locator('.print-page-canvas canvas[data-render-backend]')).toBeVisible()
  expect(await author()).toEqual(before)
  await dialog.getByRole('button', { name: /^取\s*消$/u }).click()
  await expect(dialog).toBeHidden()
  await page.evaluate(() => window.sheetPrintFixture.open())
  await expect(ignore).not.toBeChecked()
  await expect(dialog.getByRole('alert')).toContainText('SHEET_PRINT_NATIVE_DYNAMIC_AREA')
})
test('the original grid preview resumes after the ignored-area output closes', async ({ page }) => {
  await page.goto(fixtureURL + '?limitedPrintArea&deferAfterPrint')
  await page.waitForFunction(() => !!window.sheetPrintFixture)
  await page.evaluate(() => window.sheetPrintFixture.pageGrid())
  const grid = page.getByRole('dialog', { name: '打印布局' })
  await expect(grid.getByText('共 1 页', { exact: true })).toBeVisible()
  await page.evaluate(() => window.sheetPrintFixture.open())
  const dialog = page.getByRole('dialog', { name: '打印设置' })
  await dialog.getByRole('checkbox', { name: '忽略打印区域' }).check()
  await expect(dialog.locator('.print-preview-toolbar').getByText('6 页', { exact: true })).toBeVisible()
  await dialog.getByRole('button', { name: '打印 / 保存为 PDF', exact: true }).click()
  await expect(dialog).toBeHidden()
  await expect(page.locator('iframe')).toHaveCount(1)
  expect(await page.evaluate(() => window.sheetPrintFixture.captures()[0]?.pages.length)).toBe(6)
  await page.evaluate(() => window.sheetPrintFixture.finishPrint())
  await expect(page.locator('iframe')).toHaveCount(0)
  await expect(grid.getByText('共 1 页', { exact: true })).toBeVisible()
})
test('active range screenshots contain real PNG pixels and optional headings change bounds', async ({ page }) => {
  await page.locator('.spreadsheet-canvas').waitFor({ state: 'visible' }).catch(() => page.locator('canvas[data-render-surface]').first().waitFor())
  const value = await page.evaluate(async () => {
    const decode = async (source: string | false) => { if (!source) return null; const image = new Image(); image.src = source; await image.decode(); return { width: image.naturalWidth, height: image.naturalHeight, prefix: source.slice(0, 22) } }
    // Wait for the watermark's real asynchronous font preparation.
    let plain: string | false = false; for (let attempt = 0; attempt < 30 && !plain; attempt++) { plain = window.sheetPrintFixture.screenshot(false); if (!plain) await new Promise(resolve => setTimeout(resolve, 30)) }
    return { plain: await decode(plain), headings: await decode(window.sheetPrintFixture.screenshot(true)) }
  })
  expect(value.plain?.prefix).toBe('data:image/png;base64,'); expect(value.headings!.width).toBeGreaterThan(value.plain!.width); expect(value.headings!.height).toBeGreaterThan(value.plain!.height)
})
test('page-grid controls remain Ant components and redraw across theme changes', async ({ page }) => {
  await page.evaluate(() => window.sheetPrintFixture.pageGrid()); await expect(page.getByText('打印布局', { exact: true })).toBeVisible()
  await expect(page.locator('.ant-drawer-section:visible').filter({ has: page.getByRole('checkbox') })).toHaveCSS('width', '312px')
  await expect(page.getByRole('checkbox', { name: '显示分页辅助线' })).toBeChecked(); await page.evaluate(() => window.sheetPrintFixture.appearance(true))
  await page.getByRole('checkbox', { name: '显示分页辅助线' }).uncheck(); await page.getByRole('checkbox', { name: '显示分页辅助线' }).check()
  await page.getByRole('button', { name: '关闭并隐藏辅助线' }).click(); await expect(page.getByText('打印布局', { exact: true })).toBeHidden()
})
test('revoking print permission closes the preview and prevents system output', async ({ page }) => {
  await page.evaluate(() => window.sheetPrintFixture.open()); await page.evaluate(() => window.sheetPrintFixture.revoke())
  await expect(page.getByRole('dialog', { name: '打印设置' })).toBeHidden()
  expect(await page.evaluate(() => { try { window.sheetPrintFixture.print(); return 'unexpected' } catch { return 'rejected' } })).toBe('rejected')
  expect(await page.evaluate(() => window.sheetPrintFixture.captures())).toEqual([])
})

test('error printing remains a per-sheet preview change until a single undoable save', async ({ page }) => {
  await page.goto(fixtureURL + '?twoFitSheets')
  await page.waitForFunction(() => !!window.sheetPrintFixture)
  const state = () => page.evaluate(() => ({ author: window.sheetPrintFixture.author(), history: window.sheetPrintFixture.history() }))
  const before = await state()
  await page.evaluate(() => window.sheetPrintFixture.open())
  const dialog = page.getByRole('dialog', { name: '打印设置' })
  await dialog.getByRole('tab', { name: '区域与分页' }).click()
  await dialog.getByRole('combobox', { name: '错误值打印为' }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('#N/A', { exact: true }).click()
  await expect(dialog.locator('.print-page-canvas canvas[data-render-backend]')).toBeVisible()
  expect(await state()).toEqual(before)
  await dialog.getByRole('button', { name: '保存页面设置', exact: true }).click()
  await expect.poll(state).toMatchObject({ history: before.history + 1, author: { sheets: { data: { printErrors: 'NA' } } } })
  expect((await state()).author).not.toHaveProperty('sheets.peer.printErrors')
  await page.evaluate(() => window.sheetPrintFixture.undo())
  await expect.poll(async () => (await state()).author).toEqual(before.author)
})

test('native print options stay local to a sheet and resetting both allows preview again', async ({ page }) => {
  await page.goto(fixtureURL + '?twoFitSheets')
  await page.waitForFunction(() => !!window.sheetPrintFixture)
  const state = () => page.evaluate(() => ({ author: window.sheetPrintFixture.author(), history: window.sheetPrintFixture.history() }))
  const before = await state()
  await page.evaluate(() => window.sheetPrintFixture.open())
  const dialog = page.getByRole('dialog', { name: '打印设置' })
  await dialog.getByRole('tab', { name: '区域与分页' }).click()
  const mono = dialog.getByRole('checkbox', { name: '黑白打印' }), draft = dialog.getByRole('checkbox', { name: '草稿质量' })
  await mono.check(); await draft.check()
  await expect(dialog.getByRole('button', { name: '打印 / 保存为 PDF' })).toBeDisabled()
  await dialog.getByRole('button', { name: '保存页面设置', exact: true }).click()
  await expect.poll(state).toMatchObject({ history: before.history + 1, author: { sheets: { data: { blackAndWhite: true, draft: true } } } })
  expect((await state()).author).not.toHaveProperty('sheets.peer.draft')
  await mono.uncheck(); await draft.uncheck()
  await expect(dialog.locator('.print-page-canvas canvas[data-render-backend]')).toBeVisible()
  await page.evaluate(() => window.sheetPrintFixture.undo())
  await expect.poll(async () => (await state()).author).toEqual(before.author)
})

test('unapplied print range survives an unrelated option edit and does not leak through save or cancel', async ({ page }) => {
  await page.goto(fixtureURL + '?twoFitSheets'); await page.waitForFunction(() => !!window.sheetPrintFixture)
  const before = await page.evaluate(() => window.sheetPrintFixture.author())
  await page.evaluate(() => window.sheetPrintFixture.open())
  const dialog = page.getByRole('dialog', { name: '打印设置' }), fields = dialog.getByRole('tab', { name: '区域与分页' })
  const area = dialog.getByRole('textbox', { name: '打印区域', exact: true }), save = dialog.getByRole('button', { name: '保存页面设置' })
  await fields.click(); const old = await area.inputValue()
  await area.fill('$A$1:D15'); await expect(save).toBeDisabled()
  await dialog.getByRole('combobox', { name: '错误值打印为' }).click()
  await page.locator('.ant-select-dropdown:visible').getByText('#N/A', { exact: true }).click()
  await expect(area).toHaveValue('$A$1:D15'); await expect(save).toBeDisabled()
  await dialog.getByRole('button', { name: '重置本表草稿' }).click(); await expect(area).toHaveValue(old)
  await area.fill('A$$1:D15'); await dialog.getByRole('button', { name: '应用区域与分页' }).click()
  await expect(save).toBeDisabled(); await expect(area).toHaveValue('A$$1:D15')
  await area.fill('A1:D15'); await dialog.getByRole('button', { name: '应用区域与分页' }).click()
  await expect(save).toBeEnabled(); await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  expect(await page.evaluate(() => window.sheetPrintFixture.author())).toEqual(before)
})
