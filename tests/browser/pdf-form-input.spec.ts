import { expect, test } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

test('PDF field drafts survive unrelated updates, block conflicts and commit before cross-page Tab', async ({ page }) => {
  await page.goto('/')
  await page.getByRole('navigation', { name: '工作台', exact: true }).getByRole('tab', { name: 'PDF', exact: true }).click()
  await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const pdf = officeAPI.getActivePdf()!, first = pdf.getPageByIndex(0)!, second = pdf.insertPage()!
    await pdf.designFormFields({ fields: [
      { id: 'local', name: 'Local', kind: 'text', maxLength: 11, defaultValue: { kind: 'text', text: 'Before' },
        widgets: [{ pageId: first.getId(), bounds: [.1, .1, .5, .15] }] },
      { id: 'remote', name: 'Remote', kind: 'text', defaultValue: { kind: 'text', text: 'Before' },
        widgets: [{ pageId: second.getId(), bounds: [.1, .1, .5, .15] }] },
    ] })
    studio.executeCommandSync('pdf.ui.go-to-page', { unitId: pdf.getId(), index: 0 })
    studio.executeCommandSync('pdf.ui.fill-forms', { unitId: pdf.getId() })
  })
  const workbench = page.locator('.pdf-workbench'), viewport = workbench.locator('.pdf-viewport')
  const input = viewport.getByRole('textbox', { name: 'Local', exact: true })
  await expect(input).toBeFocused()
  await input.fill('Draft beyond limit')
  await input.press('Tab')
  await expect(input).toBeFocused()
  await expect(input).toHaveValue('Draft beyond limit')
  await expect(workbench.getByText('此 PDF 字段最多允许 11 个字符。', { exact: true })).toBeVisible()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getFormFields().find(field => field.name === 'Local')!.value))
    .toEqual({ kind: 'text', text: 'Before' })
  await input.fill('Local draft')
  await input.dispatchEvent('compositionstart')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.setFormFieldValue(pdf.getFormFields().find(field => field.name === 'Remote')!.fieldId, { kind: 'text', text: 'Changed elsewhere' })
  })
  await expect(input).toHaveValue('Local draft')
  await expect(input).toBeFocused()
  await input.press('Tab')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 1 页，共 2 页')
  await input.dispatchEvent('compositionend')
  await evaluateWorkbench(page, ({ studio }) => {
    const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.next-field') event.cancel = true
    })
    Object.assign(window, { releasePdfFieldNavigation: () => cancel.dispose() })
  })
  await input.press('Tab')
  await expect(input).toBeFocused()
  await expect(input).toHaveValue('Local draft')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActivePdf()!.getFormFields().find(field => field.name === 'Local')!.value))
    .toEqual({ kind: 'text', text: 'Before' })
  await page.evaluate(() => (window as Window & { releasePdfFieldNavigation: () => void }).releasePdfFieldNavigation())
  await evaluateWorkbench(page, ({ studio }) => {
    const veto = studio.events.addEvent('BeforeCommandExecute', event => {
      if (event.id === 'pdf.ui.go-to-page') event.cancel = true
    })
    Object.assign(window, { releasePageVeto: () => veto.dispose() })
  })
  await input.press('Tab')
  await expect(input).toBeFocused()
  await expect(input).toHaveValue('Local draft')
  expect(await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    return pdf.getFormFields().find(field => field.name === 'Local')!.value
  })).toEqual({ kind: 'text', text: 'Before' })
  await page.evaluate(() => (window as Window & { releasePageVeto: () => void }).releasePageVeto())
  await input.press('Tab')
  const remote = viewport.getByRole('textbox', { name: 'Remote', exact: true })
  await expect(remote).toBeFocused()
  await expect(remote).toHaveValue('Changed elsewhere')
  await remote.fill('Retain this draft')
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const pdf = officeAPI.getActivePdf()!
    pdf.setFormFieldValue(pdf.getFormFields().find(field => field.name === 'Remote')!.fieldId, { kind: 'text', text: 'New remote value' })
  })
  await expect(remote).toHaveValue('Retain this draft')
  await expect(workbench.getByText('此字段已被其他操作修改。当前输入已保留，请按 Esc 载入新值后继续。', { exact: true })).toBeVisible()
  await remote.press('Shift+Tab')
  await expect(viewport).toHaveAttribute('aria-label', 'PDF 第 2 页，共 2 页')
  await remote.press('Escape')
  expect(await evaluateWorkbench(page, async ({ officeAPI }) => {
    const source = officeAPI.getActivePdf()!, reopened = await officeAPI.openPdf(await source.exportPdf(), { makeCurrent: false })
    try { return reopened.getFormFields().map(field => [field.name, field.value]) }
    finally { officeAPI.closePdf(reopened.getId()) }
  })).toEqual([['Local', { kind: 'text', text: 'Local draft' }], ['Remote', { kind: 'text', text: 'New remote value' }]])
})
