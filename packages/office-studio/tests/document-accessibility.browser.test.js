import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import vue from '@vitejs/plugin-vue'

// Deferred real Canvas/Ant TextArea semantics and keyboard contracts. DOM speech
// regions do not constitute acceptance with a native screen reader or native IME.
const route = '/__document-accessibility__'
const fixture = `<!doctype html><html lang="zh-CN"><head><meta charset="utf-8"><style>body{margin:0}#app{display:flex;height:100vh}section{width:50%;height:100%;min-width:0}</style></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, ref, shallowRef } from 'vue'
import { Button, ConfigProvider, theme } from 'antdv-next'
import DocumentCanvasViewport from '/packages/office-studio/src/components/document/DocumentCanvasViewport.vue'
import { createBlankDocument } from '/packages/office-studio/src/domain/model'
import { createOfficeI18n } from '/packages/office-studio/src/i18n/office-i18n'
import { createParagraph, createTable, collapsedSelection } from '/packages/office-studio/src/features/document/model/document-model'
const initial=createBlankDocument();initial.id='shared-document'
initial.blocks=['First paragraph','Hidden paragraph','Third paragraph'].map((text,index)=>({...createParagraph(text),id:'p'+index}))
const model=shallowRef(initial),selection=ref(collapsedSelection({blockId:'p0',offset:0})),dark=ref(false),readOnly=ref(false),view=ref(),commands=[]
const permission={documentId:initial.id,userId:'reader'}
window.accessibilityFixture={
 selection:()=>JSON.parse(JSON.stringify(selection.value)),snapshot:()=>JSON.parse(JSON.stringify(model.value)),
 select:(id,offset=0)=>{selection.value=collapsedSelection({blockId:id,offset})},
 deny:id=>{model.value={...model.value,permissionRules:[{id:'hide',scope:'paragraph',targetId:id,action:'view',effect:'deny',userIds:[]}]}},
 readOnly:value=>{readOnly.value=value}, commands:()=>commands.slice(),
 selectTable:()=>{const table=createTable(1,2);model.value={...model.value,blocks:[...model.value.blocks,
   {...createParagraph(),id:'keyboard-table',type:'table',runs:[],metadata:{table}}]}
   selection.value=collapsedSelection({blockId:'keyboard-table',row:0,col:0,cellBlockId:table.rows[0].cells[0].blocks[0].id,offset:0})},
 dark:()=>{dark.value=!dark.value}
}
createApp({render:()=>h(ConfigProvider,{theme:{algorithm:dark.value?theme.darkAlgorithm:theme.defaultAlgorithm}},()=>[0,1].map(index=>h('section',{'data-owner':index},[
 h(DocumentCanvasViewport,{ref:index?undefined:view,model:model.value,selection:selection.value,zoom:100,
  permissionContext:{...permission,readOnly:readOnly.value},onCommand:command=>{commands.push(command)},
  'onUpdate:selection':value=>{selection.value=value}}),
 h(Button,{'data-after-editor':index},()=> '下一项')
]))) }).use(createOfficeI18n()).mount('#app')
</script></body></html>`

let server, browser, page, base, errors
beforeAll(async () => {
  server = await createServer({ configFile: false, cacheDir: 'node_modules/.vite-docs/document-accessibility', optimizeDeps: { entries: ['packages/office-studio/src/components/DocumentWorkbench.vue'], include: ['vue', 'pinia', 'antdv-next'] }, root: process.cwd(), plugins: [vue(), { name: 'document-accessibility-fixture',
    configureServer(server) { server.middlewares.use(async (req, res, next) => {
      if (req.url?.split('?')[0] !== route) return next()
      try { res.setHeader('Content-Type', 'text/html; charset=utf-8'); res.end(await server.transformIndexHtml(route, fixture)) } catch (error) { next(error) }
    }) } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); base = server.resolvedUrls.local[0]
  browser = await chromium.launch({ channel: 'msedge', headless: true })
})
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage()
  page.on('pageerror', error => errors.push(error.message))
  const scriptError = new Promise((_, reject) => page.once('pageerror', reject))
  await page.goto(new URL(route, base).href, { waitUntil: 'commit', timeout: 90_000 })
  await Promise.race([scriptError, page.locator('[data-owner="0"]').getByRole('textbox', { name: '文档文字输入', exact: true }).waitFor({ timeout: 90_000 })])
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })

test('each input bridge describes its own semantic document and only the focused owner announces', async () => {
  const first = page.locator('[data-owner="0"]'), second = page.locator('[data-owner="1"]')
  const input = first.getByRole('textbox', { name: '文档文字输入', exact: true })
  await input.focus()
  await expect(first.getByRole('status')).toContainText('First paragraph')
  await expect(second.getByRole('status')).toHaveText('')
  const one = await input.getAttribute('aria-describedby'), two = await second.getByRole('textbox', { name: '文档文字输入', exact: true }).getAttribute('aria-describedby')
  assert.ok(one); assert.notEqual(one, two)
  await expect(page.locator('#' + one)).toContainText('First paragraph')
  await second.getByRole('textbox', { name: '文档文字输入', exact: true }).focus()
  await expect(first.getByRole('status')).toHaveText('')
  await expect(second.getByRole('status')).toContainText('First paragraph')
  await page.evaluate(() => window.accessibilityFixture.dark())
  assert.equal(await input.getAttribute('aria-describedby'), one, 'theme changes retain the input association')
})

test('paragraph movement skips denied content, extends selection and leaves the authored document unchanged', async () => {
  await page.evaluate(() => window.accessibilityFixture.deny('p1'))
  const original = await page.evaluate(() => window.accessibilityFixture.snapshot())
  const first = page.locator('[data-owner="0"]'), input = first.getByRole('textbox', { name: '文档文字输入', exact: true })
  await input.focus(); await input.press('Control+ArrowDown')
  await expect.poll(() => page.evaluate(() => window.accessibilityFixture.selection().focus.blockId)).toBe('p2')
  await expect(first.getByRole('status')).toContainText('Third paragraph')
  await input.press('Control+Shift+ArrowUp')
  const selected = await page.evaluate(() => window.accessibilityFixture.selection())
  assert.equal(selected.anchor.blockId, 'p2'); assert.equal(selected.focus.blockId, 'p0')
  assert.deepEqual(await page.evaluate(() => window.accessibilityFixture.snapshot()), original)
  await page.evaluate(() => window.accessibilityFixture.select('p1'))
  await expect(first.locator('.document-accessibility-mirror')).not.toContainText('Hidden paragraph')
  await expect(first.getByRole('status')).toHaveText('当前位置无查看权限')
})

test('the live region remains silent during a composition session and clears on blur', async () => {
  const first = page.locator('[data-owner="0"]'), input = first.getByRole('textbox', { name: '文档文字输入', exact: true })
  await input.focus(); await expect(first.getByRole('status')).toContainText('First paragraph')
  await input.dispatchEvent('compositionstart', { data: '' })
  await expect(first.getByRole('status')).toHaveText('')
  await input.dispatchEvent('compositionend', { data: '' })
  await page.locator('[data-owner="1"]').getByRole('textbox', { name: '文档文字输入', exact: true }).focus()
  await expect(first.getByRole('status')).toHaveText('')
})

test('editable Tab still runs the office command and Escape permits keyboard focus to leave', async () => {
  const first = page.locator('[data-owner="0"]'), input = first.getByRole('textbox', { name: '文档文字输入', exact: true })
  const next = first.getByRole('button', { name: '下一项' })
  await page.evaluate(() => window.accessibilityFixture.selectTable())
  await input.focus()
  await input.press('Tab')
  await expect(input).toBeFocused()
  await expect.poll(() => page.evaluate(() => window.accessibilityFixture.commands().map(command => command.id))).toEqual(['doc.command.table-tab'])
  await expect(input).toHaveAttribute('aria-description', /Esc.*Tab/)
  await input.press('Escape')
  await page.keyboard.press('Tab')
  await expect(next).toBeFocused()
  assert.equal(await page.evaluate(() => window.accessibilityFixture.commands().length), 1)
  await page.evaluate(() => window.accessibilityFixture.readOnly(true))
  await expect(input).toHaveAttribute('readonly', '')
  await input.focus()
  await page.keyboard.press('Tab')
  await expect(next).toBeFocused()
})
