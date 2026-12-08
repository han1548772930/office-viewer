import assert from 'node:assert/strict'
import { fileURLToPath } from 'node:url'
import { test, expect } from '@playwright/test'

const fixturePath = fileURLToPath(new URL('../../packages/office-studio/tests/fixtures/sheet-native-editable-range.html', import.meta.url))
const baseURL = '/@fs/' + fixturePath.replaceAll('\\', '/')
test.use({ viewport: { width: 1600, height: 900 } })
test('structure menu is disabled; a correct range password resumes canvas editing without disabling worksheet protection', async ({ page }) => {
  test.setTimeout(60_000)
  
  const errors = []; page.on('pageerror', error => errors.push(error.message))
  try {
    await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
    await page.goto(baseURL)
    const grid = page.getByRole('grid', { name: '工作表画布', exact: true })
    const editor = page.locator('.canvas-cell-input input, .canvas-cell-input textarea')
    const dialog = page.getByRole('dialog', { name: '解锁可编辑区域', exact: true })
    const name = page.getByRole('textbox', { name: '名称框', exact: true })
    await expect(page.getByRole('button', { name: '添加工作表', exact: true })).toBeDisabled()
    await grid.press('F2'); await expect(dialog).toBeVisible()
    const secret = dialog.locator('input[type="password"]')
    await secret.fill('wrong'); await dialog.getByRole('button', { name: '解锁', exact: true }).click()
    await expect(dialog.getByRole('alert')).toContainText('密码不正确')
    await secret.fill('password'); await dialog.getByRole('button', { name: '解锁', exact: true }).click()
    await expect(dialog).toBeHidden(); await expect(editor).toBeFocused()
    await editor.fill('Quarterly budget'); await editor.press('Enter')
    await expect.poll(() => page.evaluate(() => window.nativeEditableFixture.value())).toBe('Quarterly budget')
    await name.fill('B1'); await name.press('Enter'); await grid.press('F2')
    await expect(editor).toHaveCount(0); await expect(dialog).toHaveCount(0)
    assert.deepEqual(errors, [])
  } finally { assert.deepEqual(errors, []) }
})
