import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__header_footer_ribbon__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><style>body{margin:0}#app{width:100%;min-width:0}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, computed, h, ref } from 'vue'
import { createOfficeI18n as createDocsFixtureI18n, createOfficeTranslator, OfficeTranslatorKey } from '/packages/office-studio/src/i18n/office-i18n'
import { ConfigProvider, theme } from 'antdv-next'
import DocumentHeaderFooterPanel from '/packages/office-studio/src/components/document/DocumentHeaderFooterPanel.vue'
import { createBlankDocument } from '/packages/office-studio/src/domain/model'
import WorkbenchRibbon from '/packages/office-studio/src/platform/ribbon/WorkbenchRibbon.vue'
import { createDocumentRibbon } from '/packages/office-studio/src/components/document/document-ribbon'
const variant = ref('grid'), dark = ref(false), locked = ref(false), longTitle = ref(false)
const requestScope = ref(7)
const area = ref('header')
const margins = ref({ marginHeader: 24, marginFooter: 24 })
const tabs = computed(() => {
  const tabs = createDocumentRibbon({
  state: { marks: {}, mixedMarks: [], paragraph: {}, hasSelection: false },
  canUndo: false, canRedo: false, outline: false, focus: false, fullscreen: false,
  paper: 'A4', orientation: 'portrait', zoom: 100, contentControlsAvailable: true, mode: 'traditional',
  headerFooter: {
    visible: true, area: area.value, requestScope: requestScope.value, disabled: locked.value,
    sectionDisabled: locked.value, contentDisabled: locked.value,
    canLinkToPrevious: true, linkedToPrevious: false, differentFirstPage: false, differentOddEven: false,
    ...margins.value,
  },
  }).filter(tab => tab.id === 'header-footer')
  if (longTitle.value) {
    const item = tabs[0].groups.find(group => group.id === 'doc-header-footer-position').items[0]
    item.popupProps = { ...item.popupProps, title: '页眉与页脚距页面边缘的位置 Header and footer position' }
    item.gridLayout = { ...item.gridLayout, width: 68, minWidth: 60 }
  }
  return tabs
})
window.headerFooterFixture = { variant, dark, locked, longTitle, requestScope }
window.headerFooterInvocations = []
const query = new URLSearchParams(location.search), showPanel = query.has('panel'), panelModel = createBlankDocument()
if (showPanel) panelModel.blocks.push({ type: 'sectionBreak', id: 'next', runs: [] })
const app = createApp({ render: () => h(ConfigProvider, {
  theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm, token: { colorPrimary: '#315bc2' } },
}, { default: () => showPanel ? h(DocumentHeaderFooterPanel, {
  open: true, model: panelModel, sectionId: query.get('section') ?? 'first', onApply: patch => window.headerFooterInvocations.push(patch), setup: margins.value, positionLocked: locked.value,
  onPosition: patch => { window.headerFooterInvocations.push(patch); margins.value = { ...margins.value, ...patch } },
}) : h(WorkbenchRibbon, {
  tabs: tabs.value, variant: variant.value, modelValue: 'header-footer',
  onExecute: (id, value) => {
    const action = typeof value === 'string' ? JSON.parse(value) : value
    window.headerFooterInvocations.push([id, action])
    if (action?.action === 'navigate') area.value = action.area
    if (action?.action === 'set-options') margins.value = { ...margins.value, ...action.patch }
  },
}) }) })
const locale = new URLSearchParams(location.search).get('labels')
if (locale) app.provide(OfficeTranslatorKey, createOfficeTranslator(locale))
app.use(createDocsFixtureI18n()).mount('#app')
</script></body></html>`

let server
let browser
let page
let baseURL
let errors

beforeAll(async () => {
  server = await createServer({
    configFile: false, optimizeDeps: { entries: ['packages/office-studio/src/components/DocumentWorkbench.vue'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), appType: 'custom', logLevel: 'error',
    plugins: [vue(), {
      name: 'header-footer-ribbon-fixture',
      configureServer(vite) {
        vite.middlewares.use(fixturePath, async (_request, response, next) => {
          try {
            response.setHeader('Content-Type', 'text/html; charset=utf-8')
            response.end(await vite.transformIndexHtml(fixturePath, fixture))
          } catch (error) { next(error) }
        })
      },
    }],
    server: { host: '127.0.0.1', port: 0, hmr: false },
  })
  await server.listen()
  const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Vite did not allocate an HTTP port')
  baseURL = `http://127.0.0.1:${address.port}${fixturePath}`
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)

afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []
  page = await browser.newPage({ viewport: { width: 1440, height: 700 } })
  page.on('pageerror', error => errors.push(error.message))
  await page.goto(baseURL, { waitUntil: 'commit', timeout: 90_000 })
  await page.getByRole('tab', { name: '页眉和页脚', exact: true }).waitFor({ timeout: 90_000 })
}, 120_000)
afterEach(async () => { await page?.close() })

async function geometry(control) {
  return control.evaluate(element => {
    const host = element.closest('.workbench-ribbon-item').getBoundingClientRect()
    const bounds = element.getBoundingClientRect()
    return {
      host: { left: host.left, right: host.right, top: host.top, bottom: host.bottom },
      height: bounds.height,
      children: Array.from(element.querySelectorAll('button, .ant-checkbox-wrapper, .ant-form-item-row, .ant-input-number')).map(child => {
        const box = child.getBoundingClientRect()
        return { label: child.textContent, left: box.left, right: box.right, top: box.top, bottom: box.bottom, height: box.height }
      }),
    }
  })
}

for (const variant of ['classic', 'grid']) test(`${variant} header/footer controls fit their real Ribbon hosts and preserve navigation focus and read-only commands`, async () => {
  await page.evaluate(value => { window.headerFooterFixture.variant.value = value }, variant)
  const controls = page.locator('.ribbon-visible-groups .header-footer-ribbon-control, .ribbon-grid-group:not(.is-hidden) .header-footer-ribbon-control')
  await expect(controls).toHaveCount(4)
  for (const control of await controls.all()) {
    const layout = await geometry(control)
    assert.ok(layout.height <= (variant === 'grid' ? 52 : 28))
    for (const child of layout.children) {
      assert.ok(child.top >= layout.host.top - 1 && child.bottom <= layout.host.bottom + 1, child.label)
      assert.ok(child.left >= layout.host.left - 1 && child.right <= layout.host.right + 1, child.label)
      assert.ok(child.height <= 24.5, child.label)
    }
  }
  const navigation = page.locator('[data-control-kind="navigation"]:visible')
  const link = navigation.getByRole('checkbox')
  const goFooter = navigation.getByRole('button', { name: '转到页脚', exact: true })
  await link.focus()
  await page.keyboard.press('Tab')
  await expect(goFooter).toBeFocused()
  if (variant === 'grid') {
    const headerBox = await navigation.getByRole('button', { name: '转到页眉', exact: true }).boundingBox()
    const linkBox = await link.boundingBox(), footerBox = await goFooter.boundingBox()
    assert.ok(linkBox.x > headerBox.x && linkBox.y < footerBox.y)
    assert.ok(Math.abs(footerBox.x - headerBox.x) < 1 && footerBox.y > headerBox.y)
  }
  const position = controls.filter({ has: page.locator('.header-footer-ribbon-control__form') })
  const rows = await position.locator('.ant-form-item-row').evaluateAll(elements => elements.map(element => {
    const row = element.getBoundingClientRect()
    const label = element.querySelector('.ant-form-item-label').getBoundingClientRect()
    const input = element.querySelector('.ant-input-number').getBoundingClientRect()
    return { height: row.height, top: row.top, labelTop: label.top, labelBottom: label.bottom, inputTop: input.top, inputBottom: input.bottom }
  }))
  assert.deepEqual(rows.map(row => row.height), [24, 24])
  for (const row of rows) assert.ok(Math.abs((row.labelTop + row.labelBottom) / 2 - (row.inputTop + row.inputBottom) / 2) <= 1)
  if (variant === 'grid') assert.ok(Math.abs(rows[1].top - rows[0].top - 28) < 0.001, 'grid rows retain the 28px pitch after browser subpixel rounding')
  for (const button of await controls.locator('button').all()) {
    await expect(button).toHaveCSS('border-width', '0px')
    await button.hover()
    await expect(button).toHaveCSS('border-width', '0px')
    await page.mouse.down()
    if (await button.isEnabled()) assert.equal(await button.evaluate(element => element.matches(':active')), true)
    await expect(button).toHaveCSS('border-width', '0px')
    await page.mouse.move(1400, 650)
    await page.mouse.up()
  }
  const input = position.getByRole('spinbutton').first()
  await input.focus()
  const footer = page.getByRole('button', { name: '转到页脚', exact: true })
  await footer.hover()
  await page.mouse.down()
  await expect(input).toBeFocused()
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [])
  await page.mouse.up()
  const header = page.getByRole('button', { name: '转到页眉', exact: true })
  await expect(header).toBeEnabled()
  await page.evaluate(() => { window.headerFooterFixture.locked.value = true })
  await expect(input).toBeDisabled()
  await expect(header).toBeEnabled()
  for (const button of await controls.locator('button').all()) await expect(button).toHaveCSS('border-width', '0px')
  const tab = page.getByRole('tab', { name: '页眉和页脚', exact: true })
  await tab.focus()
  await header.hover()
  await page.mouse.down()
  await expect(tab).toBeFocused()
  await page.mouse.up()
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [
    ['doc.operation.header-footer-control', { action: 'navigate', area: 'footer', requestScope: 7 }],
    ['doc.operation.header-footer-control', { action: 'navigate', area: 'header', requestScope: 7 }],
  ])
  assert.deepEqual(errors, [])
})

test('the English header/footer fields show the same localized labels in the toolbar, popup and date dialog', async () => {
  await page.goto(baseURL + '?labels=en-US')
  const insertion = page.locator('[data-control-kind="insertion"]:visible')
  await insertion.getByRole('button', { name: 'Page number', exact: true }).click()
  await expect(page.getByRole('menuitem', { name: 'Current page', exact: true })).toBeVisible()
  await expect(page.getByRole('menuitem', { name: 'Total pages', exact: true })).toBeVisible()
  await insertion.getByRole('button', { name: 'Page number', exact: true }).click()
  await insertion.getByRole('button', { name: 'Date & time', exact: true }).click()
  const dialog = page.getByRole('dialog', { name: 'Date & time', exact: true })
  await expect(dialog.getByRole('checkbox', { name: 'Update automatically' })).toBeChecked()
  await expect(dialog.getByRole('combobox', { name: 'Date & time' })).toBeVisible()
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [])
})

test('clearing a header distance emits zero; a geometry lock disables only the two distance fields', async () => {
  await page.goto(baseURL + '?panel')
  const panel = page.locator('.header-footer-panel:visible')
  const distances = panel.getByRole('spinbutton')
  await expect(distances).toHaveCount(2)
  await distances.first().fill(''); await distances.first().press('Tab')
  await expect.poll(() => page.evaluate(() => window.headerFooterInvocations)).toEqual([{ marginHeader: 0 }])
  await page.evaluate(() => { window.headerFooterFixture.locked.value = true })
  await expect(distances.first()).toBeDisabled(); await expect(distances.last()).toBeDisabled()
  await expect(panel.getByRole('checkbox', { name: '首页不同', exact: true })).toBeEnabled()
})

test('section options use checkboxes; only a later section offers a story-specific link', async () => {
  await page.goto(baseURL + '?panel')
  const panel = page.locator('.header-footer-panel:visible')
  await expect(panel.getByRole('checkbox', { name: /链接到前一节/ })).toHaveCount(0)
  await panel.getByRole('checkbox', { name: '首页不同', exact: true }).click()
  await panel.getByRole('checkbox', { name: '奇偶页不同', exact: true }).click()
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [{ differentFirstPage: true }, { differentOddEven: true }])

  await page.goto(baseURL + '?panel&section=next')
  const header = panel.getByRole('checkbox', { name: '页眉：链接到前一节', exact: true })
  await expect(header).toBeChecked()
  await header.click()
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [{ storyLinkToPrevious: { header: false } }])
})

test('the compact title and chevron share a centered caption and hover stays inside the trigger', async () => {
  await page.setViewportSize({ width: 800, height: 700 })
  const button = page.locator('.ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-header-footer-position"]').getByRole('button', { name: /^位\s*置$/ })
  await expect(button).toBeVisible()
  const metrics = await button.evaluate(element => {
    const trigger = element.getBoundingClientRect()
    const caption = element.querySelector('.header-footer-ribbon-group__caption').getBoundingClientRect()
    const label = element.querySelector('.header-footer-ribbon-group__caption > span').getBoundingClientRect()
    const arrow = element.querySelector('svg').getBoundingClientRect()
    return { height: trigger.height, triggerCenterX: trigger.x + trigger.width / 2, triggerCenterY: trigger.y + trigger.height / 2,
      captionCenterX: caption.x + caption.width / 2, captionCenterY: caption.y + caption.height / 2,
      labelCenterY: label.y + label.height / 2, arrowCenterY: arrow.y + arrow.height / 2, aboveY: trigger.top - 4 }
  })
  assert.equal(metrics.height, 24)
  assert.ok(Math.abs(metrics.triggerCenterX - metrics.captionCenterX) <= 1)
  assert.ok(Math.abs(metrics.triggerCenterY - metrics.captionCenterY) <= 1)
  assert.ok(Math.abs(metrics.labelCenterY - metrics.arrowCenterY) <= 1)
  await button.hover()
  assert.equal(await button.evaluate(element => element.matches(':hover')), true)
  await page.mouse.move(metrics.triggerCenterX, metrics.aboveY)
  assert.equal(await button.evaluate(element => element.matches(':hover')), false)
  assert.equal(await button.locator('..').evaluate(element => getComputedStyle(element).backgroundColor), 'rgba(0, 0, 0, 0)')
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [])
  assert.deepEqual(errors, [])
})

test('the compact position popup keeps both label/input rows together and forwards one scoped step change', async () => {
  await page.setViewportSize({ width: 800, height: 700 })
  await page.locator('.ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-header-footer-position"]').getByRole('button', { name: /^位\s*置$/ }).click()
  const control = page.locator('.ant-popover .header-footer-ribbon-control[data-control-kind="position"]')
  await expect(control).toBeVisible()
  const rows = control.locator('.ant-form-item-row')
  await expect(rows).toHaveCount(2)
  await expect.poll(() => rows.evaluateAll(elements => elements.map(element => Math.round(element.getBoundingClientRect().height)))).toEqual([24, 24])
  await control.getByRole('spinbutton').first().press('ArrowUp')
  await expect.poll(() => page.evaluate(() => window.headerFooterInvocations)).toEqual([
    ['doc.operation.header-footer-control', { action: 'set-options', patch: { marginHeader: 25 }, requestScope: 7 }],
  ])
  await expect(control).toBeHidden()
  assert.deepEqual(errors, [])
})

test('a constrained compact caption truncates a long title inside the real hover target', async () => {
  await page.setViewportSize({ width: 800, height: 700 })
  await page.evaluate(() => { window.headerFooterFixture.longTitle.value = true })
  const button = page.locator('.ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-header-footer-position"] .header-footer-ribbon-group__trigger')
  await expect(button).toBeVisible()
  const metrics = await button.evaluate(element => {
    const trigger = element.getBoundingClientRect(), caption = element.querySelector('.header-footer-ribbon-group__caption')
    const label = caption.querySelector('span'), labelBox = label.getBoundingClientRect(), arrow = caption.querySelector('svg').getBoundingClientRect()
    return { trigger: { left: trigger.left, right: trigger.right, top: trigger.top, bottom: trigger.bottom },
      label: { left: labelBox.left, right: labelBox.right, clientWidth: label.clientWidth, scrollWidth: label.scrollWidth },
      arrow: { left: arrow.left, right: arrow.right, top: arrow.top, bottom: arrow.bottom }, overflow: getComputedStyle(label).textOverflow }
  })
  assert.equal(metrics.overflow, 'ellipsis'); assert.ok(metrics.label.scrollWidth > metrics.label.clientWidth)
  assert.ok(metrics.label.left >= metrics.trigger.left && metrics.label.right <= metrics.trigger.right)
  assert.ok(metrics.arrow.left >= metrics.trigger.left && metrics.arrow.right <= metrics.trigger.right)
  assert.ok(Math.abs((metrics.arrow.top + metrics.arrow.bottom) / 2 - (metrics.trigger.top + metrics.trigger.bottom) / 2) <= 1)
  await button.hover()
  assert.equal(await button.evaluate(element => element.matches(':hover')), true)
  await page.mouse.move(metrics.trigger.right + 3, (metrics.trigger.top + metrics.trigger.bottom) / 2)
  assert.equal(await button.evaluate(element => element.matches(':hover')), false)
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [])
  assert.deepEqual(errors, [])
})

for (const appearance of [{ variant: 'grid', dark: true }]) test(`${appearance.variant} compact position popups close on permission, request scope and layout changes`, async () => {
  await page.evaluate(value => {
    window.headerFooterFixture.variant.value = value.variant
    window.headerFooterFixture.dark.value = value.dark
  }, appearance)
  await page.setViewportSize({ width: 800, height: 700 })
  const button = page.locator('[data-ribbon-item="doc-header-footer-position"]:visible, .ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-header-footer-position"]')
    .getByRole('button', { name: /^位\s*置$/ })
  const control = page.locator('.ant-popover .header-footer-ribbon-control[data-control-kind="position"]')
  await button.click()
  await expect(control).toBeVisible()
  await page.evaluate(() => { window.headerFooterFixture.locked.value = true })
  await expect(button).toBeDisabled()
  await expect(button).toHaveAttribute('aria-expanded', 'false')
  await expect(control).toBeHidden()
  await page.evaluate(() => { window.headerFooterFixture.locked.value = false })
  await expect(button).toBeEnabled()
  await expect(control).toBeHidden()
  await button.click()
  await expect(control).toBeVisible()
  await page.evaluate(() => { window.headerFooterFixture.requestScope.value = 8 })
  await expect(button).toHaveAttribute('aria-expanded', 'false')
  await expect(control).toBeHidden()
  await button.click()
  await expect(control).toBeVisible()
  await page.setViewportSize({ width: 1440, height: 700 })
  await expect(button).toBeHidden()
  await expect(control).toBeHidden()
  await page.setViewportSize({ width: 800, height: 700 })
  await expect(button).toBeVisible()
  await expect(button).toHaveAttribute('aria-expanded', 'false')
  await expect(control).toBeHidden()
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [])
  await button.click()
  await control.getByRole('spinbutton').first().press('ArrowUp')
  await expect.poll(() => page.evaluate(() => window.headerFooterInvocations)).toEqual([
    ['doc.operation.header-footer-control', { action: 'set-options', patch: { marginHeader: 25 }, requestScope: 8 }],
  ])
  await expect(control).toBeHidden()
  assert.deepEqual(errors, [])
})

test.each(['classic', 'grid'])('%s overflow presents the complete position form without reusing the compact trigger height', async variant => {
  await page.evaluate(value => { window.headerFooterFixture.variant.value = value }, variant)
  await page.setViewportSize({ width: 260, height: 700 })
  await page.getByRole('button', { name: '更多功能', exact: true }).click()
  const panel = page.getByRole('dialog', { name: '更多功能', exact: true })
  const control = panel.locator('[data-ribbon-item="doc-header-footer-position"] .header-footer-ribbon-control')
  await expect(control).toBeVisible()
  await expect(control.getByRole('spinbutton')).toHaveCount(2)
  await expect.poll(() => control.evaluate(element => Math.round(element.getBoundingClientRect().height))).toBe(52)
  const layout = await geometry(control)
  assert.ok(Math.abs(layout.height - 52) < 0.5)
  for (const child of layout.children) {
    assert.ok(child.top >= layout.host.top - 1 && child.bottom <= layout.host.bottom + 1, child.label)
    assert.ok(child.left >= layout.host.left - 1 && child.right <= layout.host.right + 1, child.label)
  }
  assert.equal(await control.locator('..').evaluate(element => getComputedStyle(element).height), '52px')
  assert.deepEqual(errors, [])
})

test('light/dark hover colors follow the shared tokens and disabled compact controls stay transparent', async () => {
  await page.setViewportSize({ width: 800, height: 700 })
  const button = page.locator('.ribbon-grid-group:not(.is-hidden) [data-ribbon-item="doc-header-footer-position"]').getByRole('button', { name: /^位\s*置$/ })
  await expect(button).toBeVisible()
  await expect(button).toHaveCSS('border-width', '0px')
  await button.hover()
  await expect(button).toHaveCSS('border-width', '0px')
  await page.mouse.down()
  assert.equal(await button.evaluate(element => element.matches(':active')), true)
  await expect(button).toHaveCSS('border-width', '0px')
  await page.mouse.move(760, 650)
  await page.mouse.up()
  await button.hover()
  const light = await button.evaluate(element => getComputedStyle(element).getPropertyValue('--ribbon-hover-background').replace(/\s/g, ''))
  await expect.poll(() => button.evaluate(element => getComputedStyle(element).backgroundColor.replace(/\s/g, ''))).toBe(light)
  await page.evaluate(() => { window.headerFooterFixture.dark.value = true })
  await expect.poll(() => button.evaluate(element => getComputedStyle(element).getPropertyValue('--ribbon-hover-background').trim())).not.toBe(light)
  const dark = await button.evaluate(element => getComputedStyle(element).getPropertyValue('--ribbon-hover-background').replace(/\s/g, ''))
  await expect.poll(() => button.evaluate(element => getComputedStyle(element).backgroundColor.replace(/\s/g, ''))).toBe(dark)
  await expect(button).toHaveCSS('border-width', '0px')
  await page.evaluate(() => { window.headerFooterFixture.locked.value = true })
  await expect(button).toBeDisabled()
  await expect(button).toHaveCSS('border-width', '0px')
  await expect.poll(() => button.evaluate(element => getComputedStyle(element).backgroundColor)).toBe('rgba(0, 0, 0, 0)')
  assert.deepEqual(await page.evaluate(() => window.headerFooterInvocations), [])
  assert.deepEqual(errors, [])
})
