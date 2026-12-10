import { readFile } from 'node:fs/promises'
import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-outline-test__'


let server
let browser
let page
let baseURL

beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-outline.html', import.meta.url), 'utf8')
  server = await createServer({
    configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-outline.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1),
    root: process.cwd(),
    publicDir: false,
    logLevel: 'error',
    plugins: [vue(), {
      name: 'document-outline-interaction-fixture',
      configureServer(vite) {
        vite.middlewares.use(fixturePath, async (_request, response, next) => {
          try {
            const html = await vite.transformIndexHtml(fixturePath, fixture)
            response.statusCode = 200
            response.setHeader('Content-Type', 'text/html; charset=utf-8')
            response.end(html)
          } catch (error) {
            next(error)
          }
        })
      },
    }],
    server: { host: '127.0.0.1', port: 0, strictPort: false, hmr: false },
  })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('The outline fixture did not bind a TCP port.')
  baseURL = `http://127.0.0.1:${address.port}${fixturePath}`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
})

afterAll(async () => {
  await browser?.close()
  await server?.close()
})

beforeEach(async () => {
  page = await browser.newPage({ viewport: { width: 1100, height: 600 } })
  await page.goto(baseURL, { waitUntil: 'commit', timeout: 90_000 })
  await expect(page.getByRole('navigation', { name: '文档大纲' })).toBeVisible({ timeout: 90_000 })
}, 120_000)

afterEach(async () => { await page?.close() })

test('outline keyboard focus is separate from activation, and Escape collapses and restores focus', async () => {
  const initial = await page.evaluate(() => window.outlineFixture.snapshot())
  const first = page.locator('[data-outline-item="heading-1"]')
  const second = page.locator('[data-outline-item="heading-2"]')
  await first.focus()
  await first.press('ArrowDown')
  await expect(second).toBeFocused()
  assert.deepEqual((await page.evaluate(() => window.outlineFixture.snapshot())).navigations, [])
  await second.press('Enter')
  await expect(second).toHaveAttribute('aria-current', 'location')
  assert.deepEqual((await page.evaluate(() => window.outlineFixture.snapshot())).navigations, ['heading-2'])
  await second.press('End')
  await expect(page.locator('[data-outline-item="heading-24"]')).toBeFocused()
  await page.locator('[data-outline-item="heading-24"]').press('Home')
  await expect(page.locator('[data-outline-item]').first()).toBeFocused()
  await page.locator('[data-outline-item]').first().press('Escape')
  const toggle = page.getByRole('button', { name: '文档大纲', exact: true })
  await expect(toggle).toBeFocused()
  await expect(toggle).toHaveAttribute('aria-expanded', 'false')
  await expect(page.getByRole('navigation', { name: '文档大纲' })).toHaveCount(0)
  await toggle.press('Enter')
  await expect(page.getByRole('navigation', { name: '文档大纲' })).toBeVisible()
  assert.equal((await page.evaluate(() => window.outlineFixture.snapshot())).model, initial.model)
})

test('floating outline starts collapsed and closes on outside interaction or heading activation', async () => {
  await page.evaluate(() => window.outlineFixture.mode('float'))
  const toggle = page.getByRole('button', { name: '文档大纲', exact: true })
  await expect(toggle).toHaveAttribute('aria-expanded', 'false')
  await toggle.click()
  await expect(page.getByRole('navigation', { name: '文档大纲' })).toBeVisible()
  await page.getByRole('button', { name: '外部按钮' }).click()
  await expect(toggle).toHaveAttribute('aria-expanded', 'false')
  await toggle.click()
  await page.locator('[data-outline-item="heading-3"]').click()
  await expect(toggle).toHaveAttribute('aria-expanded', 'false')
  await expect(toggle).toBeFocused()
  assert.deepEqual((await page.evaluate(() => window.outlineFixture.snapshot())).navigations, ['heading-3'])
})

test('active headings scroll into view without stealing focus and update by stable ID after edits', async () => {
  const outside = page.getByRole('button', { name: '外部按钮' })
  await outside.focus()
  await page.evaluate(() => window.outlineFixture.activate('heading-24'))
  const last = page.locator('[data-outline-item="heading-24"]')
  await expect(last).toHaveAttribute('aria-current', 'location')
  await expect.poll(() => page.evaluate(() => {
    const container = document.querySelector('.document-outline__navigation').getBoundingClientRect()
    const item = document.querySelector('[data-outline-item="heading-24"]').getBoundingClientRect()
    return item.top >= container.top && item.bottom <= container.bottom + 1
  })).toBe(true)
  await expect(outside).toBeFocused()
  await page.evaluate(() => window.outlineFixture.rename('heading-24', '重命名的章节'))
  await expect(last).toHaveText('重命名的章节')
  await page.evaluate(() => window.outlineFixture.remove('heading-24'))
  await expect(last).toHaveCount(0)
  await expect(page.locator('[data-outline-item]')).toHaveCount(24)
  await page.evaluate(() => { window.outlineFixture.activate('heading-1'); window.outlineFixture.width(160) })
  await expect.poll(() => page.locator('.document-outline').evaluate((element) => element.getBoundingClientRect().width)).toBe(160)
  await expect(outside).toBeFocused()
})

test('authored Title is navigable and replaces the virtual title after a live model update', async () => {
  await page.evaluate(() => window.outlineFixture.title())
  const title = page.locator('[data-outline-item="real-title"]')
  await expect(title).toHaveText('作者文档标题')
  await expect(page.locator('.document-outline__item.is-title')).toHaveCount(1)
  await title.click()
  await expect(title).toHaveAttribute('aria-current', 'location')
  assert.deepEqual((await page.evaluate(() => window.outlineFixture.snapshot())).navigations, ['real-title'])
})

test('the real Ant controls follow ConfigProvider themes and disabled navigation cannot emit a new target', async () => {
  const panel = page.locator('.document-outline'), first = page.locator('[data-outline-item="heading-1"]')
  const before = await panel.evaluate(element => getComputedStyle(element).backgroundColor)
  await page.evaluate(() => window.outlineFixture.appearance(true))
  await expect.poll(() => panel.evaluate(element => getComputedStyle(element).backgroundColor)).not.toBe(before)
  await expect(first).toHaveClass(/ant-btn/)
  await first.focus()
  await page.evaluate(() => window.outlineFixture.disabled(true))
  await expect(first).toBeDisabled()
  await first.evaluate(element => Promise.all(element.getAnimations().map(animation => animation.finished)))
  const color = await first.evaluate(element => getComputedStyle(element).color)
  await first.hover({ force: true })
  await expect.poll(() => first.evaluate(element => getComputedStyle(element).color)).toBe(color)
  await first.dispatchEvent('click')
  assert.deepEqual((await page.evaluate(() => window.outlineFixture.snapshot())).navigations, [])
  await page.evaluate(() => { window.outlineFixture.disabled(false); window.outlineFixture.appearance(false) })
  await expect.poll(() => panel.evaluate(element => getComputedStyle(element).backgroundColor)).toBe(before)
  await first.focus(); await first.press('Enter')
  assert.deepEqual((await page.evaluate(() => window.outlineFixture.snapshot())).navigations, ['heading-1'])
})

test('an empty outline has no landmark; adding an authored title restores the localized navigation', async () => {
  await page.goto(baseURL + '?labels=en-US')
  const nav = page.getByRole('navigation', { name: 'Outline', exact: true })
  await expect(nav).toBeVisible()
  await page.evaluate(() => window.outlineFixture.clear())
  await expect(page.locator('[data-outline-toggle]')).toHaveCount(0)
  await expect(nav).toHaveCount(0)
  await page.evaluate(() => window.outlineFixture.title())
  await expect(nav.getByRole('button')).toHaveCount(1)
  await nav.getByRole('button').click()
  assert.deepEqual((await page.evaluate(() => window.outlineFixture.snapshot())).navigations, ['real-title'])
})
