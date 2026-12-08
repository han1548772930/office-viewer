import { expect, test, type Page } from '@playwright/test'

let pageErrors: string[] = []
test.beforeEach(({ page }) => { pageErrors = []; page.on('pageerror', error => pageErrors.push(error.message)) })
test.afterEach(() => { expect(pageErrors).toEqual([]) })

async function structured(page: Page, query = 'blank') {
  await page.goto(`/packages/office-studio/tests/fixtures/document-structured-workbench.html?${query}`, { waitUntil: 'commit' })
  await page.waitForFunction(() => (window as any).documentStructuredFixture?.ready(), undefined, { timeout: 60_000 })
}
async function structuredState(page: Page) {
  return page.evaluate(() => { const fixture = (window as any).documentStructuredFixture
    return { model: fixture.snapshot(), history: fixture.history(), location: fixture.selection() }
  })
}

test('形状: a stale picker cannot steal focus after the document caret changes', async ({ page }) => {
  await structured(page)
  await page.evaluate(() => {
    const fixture = (window as any).documentStructuredFixture
    fixture.select('tail', 1); fixture.operation('doc.command.menu-insert-shape')
  })
  const dialog = page.getByRole('dialog', { name: '插入形状', exact: true })
  await expect(dialog).toBeVisible()
  await page.evaluate(() => (window as any).documentStructuredFixture.select('empty', 0))
  const before = await structuredState(page)
  await dialog.locator('.ant-modal-close').click()
  await expect(dialog).toBeHidden()
  await expect(page.locator('.document-input-bridge')).not.toBeFocused()
  expect(await structuredState(page)).toEqual(before)
})

test('表格属性: closing the Modal restores the selected cell and Canvas focus', async ({ page }) => {
  await structured(page, 'table')
  await page.evaluate(() => (window as any).documentStructuredFixture.select('table-cell', 1))
  const before = await structuredState(page)
  await page.getByRole('textbox', { name: '文档名称', exact: true }).focus()
  await page.evaluate(() => (window as any).documentStructuredFixture.operation('doc.operation.open-table-properties', { tableId: 'table', kind: 'table' }))
  const dialog = page.getByRole('dialog', { name: '表格属性', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  await expect(page.locator('.document-input-bridge')).toBeFocused()
  expect(await structuredState(page)).toEqual(before)
})

test('日期和时间: cancel returns focus to the current header without changing its content or history', async ({ page }) => {
  await structured(page, 'auxiliary')
  await page.evaluate(() => (window as any).documentStructuredFixture.select('header-code-p', 1, 'header-code-p', 1, { kind: 'story', sectionId: 'first', story: 'header' }))
  const before = await structuredState(page)
  await page.getByRole('tab', { name: '页眉和页脚', exact: true }).click()
  await page.getByRole('button', { name: '日期和时间', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: '日期和时间', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.locator('.ant-modal-close').click()
  await expect(dialog).toBeHidden()
  await expect(page.locator('.document-input-bridge')).toBeFocused()
  expect(await structuredState(page)).toEqual(before)
})

test('页眉和页脚属性组件: the retained panel emits completion after closing and returns focus', async ({ page }) => {
  await structured(page)
  await page.evaluate(() => (window as any).documentStructuredFixture.select('tail', 1))
  const before = await structuredState(page)
  await page.getByRole('textbox', { name: '文档名称', exact: true }).focus()
  // The retained property component is mounted by the production workbench;
  // modern header/footer navigation uses its contextual Ribbon instead.
  await page.evaluate(() => {
    let component = (document.querySelector('.document-workbench') as any).__vueParentComponent
    while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent
    component.setupState.headerFooterPanelOpen = true
  })
  const dialog = page.getByRole('dialog', { name: '页眉和页脚', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.locator('.ant-modal-close').click()
  await expect(dialog).toBeHidden()
  await expect(page.locator('.document-input-bridge')).toBeFocused()
  expect(await structuredState(page)).toEqual(before)
})

test('图表数据: cancel returns focus to its parent editor without committing the draft', async ({ page }) => {
  await structured(page)
  await page.evaluate(() => {
    (window as any).documentStructuredFixture.select('tail', 1)
    ;(window as any).documentStructuredFixture.operation('doc.operation.open-chart-editor')
  })
  const before = await structuredState(page)
  const chart = page.getByRole('dialog', { name: '插入图表', exact: true })
  await chart.getByRole('tab', { name: '数据', exact: true }).click()
  const open = chart.getByRole('button', { name: '编辑数据表', exact: true })
  await open.click()
  const dialog = page.getByRole('dialog', { name: '编辑图表数据', exact: true })
  await expect(dialog.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await dialog.getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dialog).toBeHidden()
  await expect(open).toBeFocused()
  expect(await structuredState(page)).toEqual(before)
})

for (const signature of [false, true]) test(`${signature ? '签名' : '内容控件属性'}: cancel preserves its form selection and restores the input bridge`, async ({ page }) => {
  await page.goto('/packages/office-studio/tests/fixtures/document-content-control-workbench.html', { waitUntil: 'commit' })
  await page.waitForFunction(() => !!(window as any).contentControlFixture, undefined, { timeout: 60_000 })
  await page.evaluate(signature => {
    const fixture = (window as any).contentControlFixture
    if (signature) {
      fixture.preparePicture()
      fixture.update('picture-control', { metadata: { nativeSignatureForm: true }, form: { required: true }, alias: '审批签名' })
      fixture.selectLogical('picture-control')
    } else fixture.select('text')
  }, signature)
  const state = () => page.evaluate(() => { const fixture = (window as any).contentControlFixture
    return { model: fixture.snapshot(), history: fixture.history(), location: fixture.input().location }
  })
  const before = await state()
  await page.getByRole('tab', { name: '内容控件', exact: true }).click()
  await page.getByRole('button', { name: signature ? '填写签名' : /^属\s*性$/, exact: true }).first().click()
  const dialog = page.getByRole('dialog', { name: signature ? '填写签名' : '内容控件属性', exact: true })
  await expect(dialog).toBeVisible()
  await dialog.locator('.ant-modal-close').click()
  await expect(dialog).toBeHidden()
  await expect(page.locator('.document-input-bridge')).toBeFocused()
  expect(await state()).toEqual(before)
})
