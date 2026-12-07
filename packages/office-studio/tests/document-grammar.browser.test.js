import assert from 'node:assert/strict'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import { createServer } from 'vite'
import vue from '@vitejs/plugin-vue'

// Deferred integration draft. Requires matching built public/compute WASM; no JS grammar substitute.
const route = '/__document-grammar__'
const fixture = `<!doctype html><html><head><meta charset="utf-8"></head><body><div id="app"></div><script type="module">
import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, shallowRef, computed, ref } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '/packages/office-studio/src/api/office-studio'
import { FDocument } from '/packages/office-studio/src/api/facade'
import { createBlankDocument } from '/packages/office-studio/src/domain/model'
import { createParagraph, createRun, runText } from '/packages/office-studio/src/features/document/model/document-model'
import { EMPTY_DOCUMENT_SPELLING_STATE } from '/packages/office-studio/src/features/document/spelling/document-spelling-session'
import DocumentSpellingPanel from '/packages/office-studio/src/components/document/DocumentSpellingPanel.vue'
const source=createBlankDocument(); source.id='grammar-browser'; source.blocks=[{...createParagraph(''),id:'p',
 runs:[createRun('🙂 This is '),createRun('the the',{bold:true}),createRun(' example.',{italic:true})]}]
const studio=new OfficeStudio({document:source,currentUserId:'writer'}),doc=new FDocument(studio,source.id)
const state=shallowRef(EMPTY_DOCUMENT_SPELLING_STATE), selected=ref(''), suggestions=shallowRef([]),error=ref(''),dark=ref(false)
const issue=computed(()=>state.value.issues.find(item=>item.id===selected.value))
doc.watchSpelling(value=>{state.value=value})
async function select(id){selected.value=id;const entry=state.value.issues.find(item=>item.id===id);suggestions.value=entry?await doc.spellingSuggestions(id,entry.host):[]}
async function scan(){try{const next=await doc.checkSpelling(undefined,{refresh:true,scope:'all'});const found=next.issues.find(item=>item.ruleId==='RepeatedWords')??next.issues[0];if(found)await select(found.id)}catch(cause){error.value=String(cause)}}
window.grammarFixture={ready:false,scan, state:()=>JSON.parse(JSON.stringify(state.value)),
 text:()=>runText(doc.getModel().blocks[0].runs),model:()=>JSON.parse(JSON.stringify(doc.getModel())),
 undo:()=>doc.undo(),redo:()=>doc.redo(),dark:()=>{dark.value=!dark.value},
 reopen:()=>{const saved=doc.save(),other=new OfficeStudio({document:saved});try{return JSON.parse(JSON.stringify(new FDocument(other,saved.id).getModel()))}finally{other.dispose()}},
 suspend:()=>doc.suspendSpelling()}
createApp({setup:()=>()=>h(ConfigProvider,{theme:{algorithm:dark.value?theme.darkAlgorithm:theme.defaultAlgorithm}},()=>h(DocumentSpellingPanel,{
 open:true,state:state.value,issue:issue.value,suggestions:suggestions.value,suggestionsLoading:false,canReplace:!!issue.value&&doc.canReplaceSpelling(issue.value),error:error.value,
 onSelect:select,onRefresh:scan,onConfigure:async patch=>{try{await doc.configureSpelling(patch,undefined,'all');await scan()}catch(cause){error.value=String(cause)}},
 onIgnore:(id,all)=>doc.ignoreSpelling(id,all,issue.value?.host),
 onReplace:(id,value)=>{try{doc.replaceSpelling(id,value,issue.value?.host)}catch(cause){error.value=String(cause)}}
}))}).mount('#app')
await scan();window.grammarFixture.ready=true
window.addEventListener('pagehide',()=>studio.dispose(),{once:true})
</script></body></html>`

let server, browser, page, base
beforeAll(async () => {
  server = await createServer({ configFile: false, cacheDir: 'node_modules/.vite-docs/document-grammar', optimizeDeps: { entries: ['packages/office-studio/src/components/DocumentWorkbench.vue'], include: ['vue', 'pinia', 'antdv-next'] }, root: process.cwd(), plugins: [vue(), { name: 'document-grammar-fixture', configureServer(server) {
    server.middlewares.use(async (request, response, next) => { if (request.url?.split('?')[0] !== route) return next(); try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await server.transformIndexHtml(route, fixture)) } catch (error) { next(error) } })
  } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); base = server.resolvedUrls.local[0]; browser = await chromium.launch({ channel: 'msedge', headless: true })
})
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => { page = await browser.newPage(); await page.goto(new URL(route, base).href, { waitUntil: 'commit', timeout: 90_000 }); await page.waitForFunction(() => window.grammarFixture?.ready, undefined, { timeout: 90_000 }) }, 120_000)

afterEach(async () => { await page?.close() })

test('real Rust grammar flows through Ant panel, source replacement, undo/redo and save/reopen', async () => {
  const original = await page.evaluate(() => window.grammarFixture.model())
  const state = await page.evaluate(() => window.grammarFixture.state())
  assert.equal(state.status, 'ready'); assert.equal(state.grammar.failedLanguages.length, 0)
  assert.ok(state.issues.some(item => item.ruleId === 'RepeatedWords' && item.word === 'the the'))
  await expect(page.getByRole('button', { name: '加入个人词典', exact: true })).toHaveCount(0)
  await page.getByLabel('替换为', { exact: true }).fill('')
  await page.getByRole('button', { name: '替换', exact: true }).click()
  assert.equal(await page.evaluate(() => window.grammarFixture.text()), '🙂 This is  example.')
  const edited = await page.evaluate(() => window.grammarFixture.model())
  assert.equal(edited.blocks[0].runs.at(-1).italic, true, 'unrelated source styling survives a grammar deletion')
  assert.equal(await page.evaluate(() => window.grammarFixture.undo()), true)
  assert.deepEqual((await page.evaluate(() => window.grammarFixture.model())).blocks, original.blocks)
  assert.equal(await page.evaluate(() => window.grammarFixture.redo()), true)
  assert.deepEqual((await page.evaluate(() => window.grammarFixture.reopen())).blocks, edited.blocks)
})

test('rule ignore and theme changes do not mutate content or create history', async () => {
  const original = await page.evaluate(() => window.grammarFixture.model())
  await page.evaluate(() => window.grammarFixture.dark())
  await page.getByRole('button', { name: '忽略此语法规则', exact: true }).click()
  const state = await page.evaluate(() => window.grammarFixture.state())
  assert.equal(state.issues.some(item => item.ruleId === 'RepeatedWords'), false)
  assert.deepEqual(await page.evaluate(() => window.grammarFixture.model()), original)
  assert.equal(await page.evaluate(() => window.grammarFixture.undo()), false)
})
