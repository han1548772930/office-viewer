import { expect, test } from '@playwright/test'

interface ModalFixture {
  ready(): boolean
  select(blockId: string, offset?: number, endId?: string, endOffset?: number): void
  dark(value: boolean): void
  operation(id: string, params?: unknown): void
  snapshot(): unknown
  history(): { undo: number; redo: number }
  selection(): unknown
  undo(): boolean
  block(id: string): { runs: Array<{ text: string }> }
}
declare global { interface Window { documentStructuredFixture: ModalFixture } }

const entries = [
  { name: '书签', operation: 'doc.operation.open-bookmarks' },
  { name: '链接', operation: 'doc.operation.open-link' },
  { name: '图片', operation: 'doc.operation.open-image' },
  { name: '代码块', prepare: 'doc.operation.insert-code-block', operation: 'doc.operation.edit-structured-block' },
  { name: '标注块', prepare: 'doc.operation.insert-callout', operation: 'doc.operation.edit-structured-block' },
  { name: '公式', operation: 'doc.operation.open-latex' },
  { name: '字体资源', operation: 'doc.operation.open-font-assets' },
  { name: '邮件合并', operation: 'doc.operation.open-mail-merge' },
  { name: '脚注设置', operation: 'doc.operation.open-footnote-settings' },
  { name: '脚注尾注', operation: 'doc.operation.open-notes' },
  { name: '页面设置', operation: 'doc.operation.open-page-settings' },
  { name: '打印', operation: 'doc.command.print' },
  { name: '形状', operation: 'doc.command.menu-insert-shape' },
  { name: '水印', operation: 'doc.operation.edit-document-watermarks' },
  { name: '目录', operation: 'doc.operation.insert-table-of-contents', params: { mode: 'custom' } },
] as const

for (const [index, entry] of entries.entries()) test(`${entry.name}: closing the actual Modal restores Canvas typing and one undoable edit`, async ({ page }) => {
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  await page.goto('/packages/office-studio/tests/fixtures/document-structured-workbench.html?blank' + (entry.name === '邮件合并' ? '&modal-owner' : ''), { waitUntil: 'commit' })
  await page.waitForFunction(() => window.documentStructuredFixture?.ready(), undefined, { timeout: 60_000 })
  const link = entry.name === '链接'
  await page.evaluate(({ dark, link, prepare }) => {
    const fixture = window.documentStructuredFixture
    fixture.dark(dark)
    fixture.select('tail', 1, 'tail', link ? 2 : 1)
    if (prepare) fixture.operation(prepare)
  }, { dark: index % 2 === 1, link, prepare: 'prepare' in entry ? entry.prepare : undefined })
  if ('prepare' in entry) {
    await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.history().undo)).toBe(1)
    await page.evaluate(() => window.documentStructuredFixture.select('tail', 1))
  }
  const input = page.getByRole('textbox', { name: '文档文字输入', exact: true })
  await input.focus()
  const before = await page.evaluate(() => ({ model: window.documentStructuredFixture.snapshot(),
    history: window.documentStructuredFixture.history(), selection: window.documentStructuredFixture.selection() }))
  // A title input is deliberately the native focus trigger. Only the editor's
  // actual completion callback can return focus to the Canvas input bridge.
  await page.getByRole('textbox', { name: '文档名称', exact: true }).focus()
  await page.evaluate(request => window.documentStructuredFixture.operation(request.operation, 'params' in request ? request.params : undefined), entry)
  const dialog = page.getByRole('dialog').last()
  await expect(dialog).toBeVisible({ timeout: 10_000 })
  await dialog.locator('.ant-modal-close').click()
  await expect(dialog).toBeHidden()
  await expect(input).toBeFocused()
  const after = await page.evaluate(() => ({ model: window.documentStructuredFixture.snapshot(),
    history: window.documentStructuredFixture.history(), selection: window.documentStructuredFixture.selection() }))
  expect(after).toEqual(before)
  await page.keyboard.insertText('Ω')
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.block('tail').runs.map(run => run.text).join(''))).toBe(link ? 'OΩtside' : 'OΩutside')
  expect(await page.evaluate(() => window.documentStructuredFixture.history())).toEqual({ undo: before.history.undo + 1, redo: 0 })
  // This fixture exposes the public document history; unlike the application
  // shell it does not wire DocumentWorkbench's undo event to its owner.
  expect(await page.evaluate(() => window.documentStructuredFixture.undo())).toBe(true)
  await expect.poll(() => page.evaluate(() => window.documentStructuredFixture.block('tail').runs.map(run => run.text).join(''))).toBe('Outside')
  expect(errors).toEqual([])
})
