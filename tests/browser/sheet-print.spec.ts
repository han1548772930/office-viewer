import { expect, test } from '@playwright/test'
import { resolve } from 'node:path'
import { createServer, type ViteDevServer } from 'vite'
// Deferred actual Ant/Canvas/output contracts. The fixture intercepts only the
// final system dialog; page planning, fonts, Canvas and PNG encoding are real.
declare global { interface Window { sheetPrintFixture: {
  open(): Promise<boolean>; close(): void; print(): void; author(): unknown; runtime(): { layout: { scale: string } }; history(): number
  configure(value: Record<string, unknown>): void; captures(): Array<{ pages: Array<{ width: number; height: number; ink: number; cssWidth: string; cssHeight: string }>; shell: boolean; pageStyle: string }>
  screenshot(headers: boolean): string | false; clipboard(): Promise<boolean>; revoke(): void; pageGrid(): Promise<boolean>; appearance(dark: boolean): void; undo(): boolean
} } }
let fixtureServer: ViteDevServer, fixtureURL: string
test.beforeAll(async () => {
  fixtureServer = await createServer({ configFile: resolve(process.cwd(), 'vite.config.ts'), root: process.cwd(),
    cacheDir: 'test-results/vite-cache/sheet-print-browser',
    server: { host: '127.0.0.1', port: 0, watch: null, hmr: false }, logLevel: 'error' })
  await fixtureServer.listen()
  const address = fixtureServer.httpServer?.address()
  if (!address || typeof address === 'string') throw new Error('No print fixture port allocated')
  fixtureURL = `http://127.0.0.1:${address.port}/packages/office-studio/tests/fixtures/sheet-print.html`
})
test.afterAll(async () => { await fixtureServer?.close() })
test.beforeEach(async ({ page }) => { await page.goto(fixtureURL); await page.waitForFunction(() => !!window.sheetPrintFixture) })
test('Ribbon print opens an actual Canvas preview with independent temporary preferences', async ({ page }) => {
  const before = await page.evaluate(() => ({ author: window.sheetPrintFixture.author(), history: window.sheetPrintFixture.history() }))
  await page.locator('[data-ribbon-item="sheet.menu.print"]').click(); await page.getByText('打印', { exact: true }).last().click()
  await expect(page.getByRole('dialog', { name: '打印设置' })).toBeVisible(); await expect(page.locator('.print-page-canvas canvas[data-render-backend]')).toBeVisible()
  await page.evaluate(() => window.sheetPrintFixture.configure({ scale: 'FitPage' }))
  await expect.poll(() => page.evaluate(() => window.sheetPrintFixture.runtime().layout.scale)).toBe('FitPage')
  expect(await page.evaluate(() => ({ author: window.sheetPrintFixture.author(), history: window.sheetPrintFixture.history() }))).toEqual(before)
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
