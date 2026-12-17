import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import { afterAll, afterEach, beforeAll, beforeEach, test } from 'vitest'
import { chromium, expect } from '@playwright/test'
import vue from '@vitejs/plugin-vue'
import { createServer } from 'vite'

const fixturePath = '/__document-drawing-clipboard__'
let server, browser, page, baseURL, errors
beforeAll(async () => {
  const fixture = await readFile(new URL('./fixtures/document-images.html', import.meta.url), 'utf8')
  server = await createServer({ configFile: false, optimizeDeps: { entries: ['packages/office-studio/tests/fixtures/document-images.html'], include: ['vue', 'pinia', 'antdv-next'] }, cacheDir: 'node_modules/.vite-docs/' + fixturePath.slice(1), root: process.cwd(), plugins: [vue(), { name: 'document-drawing-clipboard', configureServer(vite) {
    vite.middlewares.use(fixturePath, async (_request, response, next) => {
      try { response.setHeader('Content-Type', 'text/html; charset=utf-8'); response.end(await vite.transformIndexHtml(fixturePath, fixture)) } catch (error) { next(error) }
    })
  } }], server: { host: '127.0.0.1', port: 0, hmr: false, watch: null }, logLevel: 'error' })
  await server.listen(); const address = server.httpServer.address()
  if (!address || typeof address === 'string') throw new Error('Missing fixture server')
  baseURL = 'http://127.0.0.1:' + address.port + fixturePath
  browser = await chromium.launch({ channel: 'msedge', headless: true })
}, 60_000)
afterAll(async () => { await browser?.close(); await server?.close() })
beforeEach(async () => {
  errors = []; page = await browser.newPage({ viewport: { width: 1440, height: 960 } })
  page.on('pageerror', error => errors.push(error.message))
}, 120_000)

afterEach(async () => { await page?.close(); assert.deepEqual(errors, []) })
const input = () => page.getByRole('textbox', { name: '文档文字输入', exact: true })
const model = () => page.evaluate(() => window.documentImageFixture.snapshot())
const chartTooltip = () => page.getByRole('tooltip').filter({ hasText: /Value: (12|24)/ })
async function loadChartHover(query = '') {
  await page.goto(baseURL + '?drawings' + query, { waitUntil: 'domcontentloaded' })
  await page.waitForFunction(() => window.documentImageFixture?.ready() && window.documentImageFixture.chartReady())
}
async function hoverChart(index = 0, part = 'data') {
  const point = await page.evaluate(({ index, part }) => window.documentImageFixture.chartPoint(part, index), { index, part })
  await page.mouse.move(point.x, point.y)
  return point
}
async function clickDrawing(kind, id, additive = false) {
  const point = await page.evaluate(({ kind, id }) => window.documentImageFixture.drawingPoint(kind, id), { kind, id })
  if (additive) await page.keyboard.down('Control')
  try { await page.mouse.click(point.x, point.y) } finally { if (additive) await page.keyboard.up('Control') }
}
const objectPlacement=(snapshot,kind)=>kind==='shape'?snapshot.shapes[0].placement:kind==='chart'?snapshot.charts[0].placement:snapshot.blocks.find(block=>block.id==='image').metadata.image
const objectInput=()=>page.getByRole('textbox',{name:'文档文字输入',exact:true}).first()
async function rightClickDrawing(kind,id){const point=await page.evaluate(({kind,id})=>window.documentImageFixture.drawingPoint(kind,id),{kind,id});await page.mouse.click(point.x,point.y,{button:'right'})}

// Deferred common object keyboard/context contracts. Native IME and real DOCX
// interoperability remain pending; the browser is not started in this phase.
test.each(['classic','grid'].flatMap(ribbon=>['shape','chart','image'].map(kind=>[ribbon,kind])))('Docs %s %s keeps object selection through repeated two-unit arrows and one transaction per key, then undo/redo/reopen',async(ribbon,kind)=>{
  await page.goto(baseURL+'?drawings&ribbon='+ribbon,{waitUntil:'domcontentloaded'});await page.waitForFunction(()=>window.documentImageFixture?.ready())
  await clickDrawing(kind,kind);await expect(objectInput()).toBeFocused()
  const before=await model(),history=await page.evaluate(()=>window.documentImageFixture.history()),location=await page.evaluate(()=>window.documentImageFixture.selection())
  await objectInput().press('ArrowRight');await objectInput().press('ArrowRight');await objectInput().press('Shift+ArrowDown')
  await expect.poll(async()=>objectPlacement(await model(),kind).positionH.posOffset).toBe(objectPlacement(before,kind).positionH.posOffset+4)
  assert.equal(objectPlacement(await model(),kind).positionV.posOffset,objectPlacement(before,kind).positionV.posOffset+10)
  assert.equal((await page.evaluate(()=>window.documentImageFixture.history())).undo,history.undo+3)
  assert.deepEqual(await page.evaluate(()=>window.documentImageFixture.selection()),location)
  const selected=await page.evaluate(()=>window.documentImageFixture.selectedObject());assert.ok(selected.shape===kind||selected.images.includes(kind)||selected.drawings.some(ref=>ref.id===kind))
  await page.evaluate(()=>window.documentImageFixture.undo());assert.equal(objectPlacement(await model(),kind).positionV.posOffset,objectPlacement(before,kind).positionV.posOffset)
  await page.evaluate(()=>window.documentImageFixture.redo());const moved=await model()
  await page.evaluate(()=>window.documentImageFixture.saveAndReopen());await page.waitForFunction(()=>window.documentImageFixture.ready())
  assert.deepEqual(objectPlacement(await model(),kind),objectPlacement(moved,kind))
},60_000)
test('Docs mixed selection moves together in one history record, a cancelled command preserves selection, and grouped right click targets the group',async()=>{
  await page.goto(baseURL+'?drawings',{waitUntil:'domcontentloaded'});await page.waitForFunction(()=>window.documentImageFixture?.ready())
  await clickDrawing('shape','shape');await clickDrawing('image','image',true);await clickDrawing('chart','chart',true)
  const before=await model(),history=await page.evaluate(()=>window.documentImageFixture.history())
  await page.evaluate(()=>window.documentImageFixture.cancelNext('doc.command.transform-drawings'));await objectInput().press('ArrowRight')
  assert.deepEqual(await model(),before);assert.equal((await page.evaluate(()=>window.documentImageFixture.selectedDrawings())).length,3)
  await objectInput().press('ArrowRight')
  for(const kind of ['shape','chart','image'])assert.equal(objectPlacement(await model(),kind).positionH.posOffset,objectPlacement(before,kind).positionH.posOffset+2)
  assert.equal((await page.evaluate(()=>window.documentImageFixture.history())).undo,history.undo+1)
  await objectInput().press('Control+g');await expect.poll(async()=>(await model()).drawingState?.groups.length??0).toBe(1)
  await page.waitForFunction(()=>window.documentImageFixture.ready());const group=(await model()).drawingState.groups[0]
  await rightClickDrawing('shape','shape');const menu=page.getByLabel('绘图右键菜单',{exact:true});await expect(menu).toBeVisible();await expect(menu.getByRole('menuitem',{name:'取消组合',exact:true})).toBeVisible()
  const selected=await page.evaluate(()=>window.documentImageFixture.selectedObject());assert.deepEqual(selected.drawings,[{kind:'group',id:group.id}]);assert.equal(selected.shape,undefined)
  await page.keyboard.press('Escape');await expect(menu).toBeHidden();await expect(objectInput()).toBeFocused()
  await objectInput().press('ArrowDown');await expect.poll(async()=>(await model()).drawingState.groups[0].placement.positionV.posOffset).toBe(group.placement.positionV.posOffset+2)
},60_000)
test.each(['shape','chart','image'])('Docs %s context Escape returns to the same Canvas and context delete is one reversible command',async kind=>{
  await page.goto(baseURL+'?drawings',{waitUntil:'domcontentloaded'});await page.waitForFunction(()=>window.documentImageFixture?.ready())
  await rightClickDrawing(kind,kind);const label=kind==='shape'?'形状右键菜单':kind==='image'?'图片右键菜单':'绘图右键菜单',menu=page.getByLabel(label,{exact:true})
  await expect(menu).toBeVisible();await page.keyboard.press('Escape');await expect(menu).toBeHidden();await expect(objectInput()).toBeFocused()
  const before=await model(),history=await page.evaluate(()=>window.documentImageFixture.history())
  await rightClickDrawing(kind,kind);await menu.getByRole('menuitem',{name:kind==='shape'?'删除形状':kind==='image'?'删除图片':'删除',exact:true}).click()
  await expect.poll(async()=>kind==='shape'?(await model()).shapes.length:kind==='chart'?(await model()).charts.length:(await page.evaluate(()=>window.documentImageFixture.images())).filter(image=>image.imageId==='image').length).toBe(0)
  assert.equal((await page.evaluate(()=>window.documentImageFixture.history())).undo,history.undo+1)
  await page.evaluate(()=>window.documentImageFixture.undo());assert.deepEqual(objectPlacement(await model(),kind),objectPlacement(before,kind))
},60_000)
test.each(['composition','permission','modified','outside-focus','deactivate','stale-menu','late-focus'])('Docs drawing keys and callbacks reject %s without editing body or the other instance',async reason=>{
  await page.goto(baseURL+'?drawings&two-workbenches',{waitUntil:'domcontentloaded'});await page.waitForFunction(()=>window.documentImageFixture?.ready())
  await clickDrawing('chart','chart');await page.evaluate(()=>window.documentImageFixture.captureObjectUi())
  if(reason==='permission')await page.evaluate(()=>window.documentImageFixture.setRules([{id:'deny',scope:'entity',targetId:'chart',action:'edit',effect:'deny',userIds:['editor']}]))
  const before=await model(),peer=await page.evaluate(()=>window.documentImageFixture.peerSnapshot()),history=await page.evaluate(()=>window.documentImageFixture.history()),peerHistory=await page.evaluate(()=>window.documentImageFixture.peerHistory())
  if(reason==='composition'){await objectInput().evaluate(element=>element.dispatchEvent(new CompositionEvent('compositionstart',{bubbles:true})));await objectInput().press('ArrowRight');await objectInput().press('Delete');await objectInput().press('Escape');await objectInput().evaluate(element=>element.dispatchEvent(new CompositionEvent('compositionend',{bubbles:true,data:''})))}
  else if(reason==='permission'){await objectInput().press('ArrowRight');await objectInput().press('Delete');await objectInput().press('Enter')}
  else if(reason==='modified'){await objectInput().press('Control+ArrowRight');await objectInput().press('Alt+Delete');await objectInput().press('Shift+Enter')}
  else if(reason==='outside-focus'){await page.getByTestId('drawing-peer').getByRole('textbox',{name:'文档名称',exact:true}).focus();await objectInput().evaluate(element=>element.dispatchEvent(new KeyboardEvent('keydown',{bubbles:true,cancelable:true,key:'Delete'})))}
  else if(reason==='deactivate'){await page.evaluate(()=>window.documentImageFixture.deactivate());await page.evaluate(()=>window.documentImageFixture.lateObjectCommand());await page.evaluate(()=>window.documentImageFixture.reactivate())}
  else if(reason==='stale-menu'){await objectInput().press('Escape');await page.evaluate(()=>window.documentImageFixture.lateObjectCommand())}
  else {await page.evaluate(()=>window.documentImageFixture.lateObjectFocus());await expect(page.getByTestId('drawing-peer').getByRole('textbox',{name:'文档文字输入',exact:true})).toBeFocused()}
  assert.deepEqual(await model(),before);assert.deepEqual(await page.evaluate(()=>window.documentImageFixture.peerSnapshot()),peer)
  assert.deepEqual(await page.evaluate(()=>window.documentImageFixture.history()),history);assert.deepEqual(await page.evaluate(()=>window.documentImageFixture.peerHistory()),peerHistory)
},60_000)

// Deferred real-pointer/Ant Tooltip contracts. The existing fixture/server are
// shared with drawing tests; synthetic composition/blur only exercise guards.
// Native Windows IME, both renderer backends and DOCX acceptance remain pending.
test.each(['classic', 'grid'])('Docs %s chart hover shows actual data and transient Canvas feedback without moving focus or history, then survives public snapshot reopen', async ribbon => {
  await loadChartHover('&ribbon=' + ribbon); await input().focus()
  const before = await model(), history = await page.evaluate(() => window.documentImageFixture.history())
  await hoverChart(0)
  await expect(chartTooltip()).toHaveText(/A\s+Value: 12/)
  await expect(input()).toBeFocused()
  const hover = await page.evaluate(() => window.documentImageFixture.chartHover())
  assert.equal(hover.id, 'chart'); assert.ok(hover.overlays > 0); assert.equal(hover.transient, true)
  await hoverChart(1); await expect(chartTooltip()).toHaveText(/B\s+Value: 24/)
  await hoverChart(0, 'title'); await expect(chartTooltip()).toBeHidden()
  await hoverChart(0, 'blank'); await expect(chartTooltip()).toBeHidden()
  assert.deepEqual((await model()).charts, before.charts); assert.deepEqual(await page.evaluate(() => window.documentImageFixture.history()), history)
  await page.evaluate(() => window.documentImageFixture.saveAndReopen())
  await page.waitForFunction(() => window.documentImageFixture.ready() && window.documentImageFixture.chartReady())
  await hoverChart(0); await expect(chartTooltip()).toHaveText(/A\s+Value: 12/)
  assert.deepEqual((await model()).charts, before.charts)
}, 60_000)

test.each(['affine', 'nonselectable', 'readonly', 'group'])('Docs %s chart content uses current physical geometry and keeps data hover independent of object editability', async mode => {
  await loadChartHover(mode === 'affine' ? '&chart-affine' : mode === 'nonselectable' ? '&chart-nonselectable' : '')
  if (mode === 'readonly') {
    await page.evaluate(() => window.documentImageFixture.chartReadOnly())
    await page.waitForFunction(() => window.documentImageFixture.ready() && window.documentImageFixture.chartReady())
  }
  if (mode === 'group') {
    await clickDrawing('shape', 'shape'); await clickDrawing('chart', 'chart', true); await input().press('Control+g')
    await expect.poll(async () => (await model()).drawingState?.groups.length ?? 0).toBe(1)
    await page.waitForFunction(() => window.documentImageFixture.ready() && window.documentImageFixture.chartReady())
  }
  const history = await page.evaluate(() => window.documentImageFixture.history()), before = (await model()).charts
  await page.evaluate(() => window.documentImageFixture.zoomChart(135))
  await page.waitForFunction(() => window.documentImageFixture.ready() && window.documentImageFixture.chartReady())
  await hoverChart(0); await expect(chartTooltip()).toHaveText(/A\s+Value: 12/)
  assert.equal((await page.evaluate(() => window.documentImageFixture.chartHover())).transient, true)
  assert.deepEqual((await model()).charts, before); assert.deepEqual(await page.evaluate(() => window.documentImageFixture.history()), history)
  await hoverChart(0, 'blank'); await expect(chartTooltip()).toBeHidden()
}, 60_000)

test.each(['leave', 'scroll', 'escape', 'blur', 'outside-focus', 'composition', 'permission', 'source', 'owner', 'deactivate', 'theme', 'viewport'])('Docs cached data tooltip clears on %s and never becomes saved chart content', async reason => {
  await loadChartHover(); await input().focus(); await hoverChart(0); await expect(chartTooltip()).toBeVisible()
  const before = (await model()).charts, history = await page.evaluate(() => window.documentImageFixture.history())
  if (reason === 'leave') await page.mouse.move(2, 2)
  else if (reason === 'scroll') await page.locator('.document-scroll').evaluate(element => { element.scrollTop += 40; element.dispatchEvent(new Event('scroll')) })
  else if (reason === 'escape') await page.keyboard.press('Escape')
  else if (reason === 'blur') await page.evaluate(() => window.dispatchEvent(new Event('blur')))
  else if (reason === 'outside-focus') await page.locator('[data-testid="workbench-ribbon"] [role="tab"]:visible').first().focus()
  else if (reason === 'composition') await input().evaluate(element => element.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true })))
  else if (reason === 'permission') await page.evaluate(() => window.documentImageFixture.setRules([{ id: 'chart-hidden', scope: 'entity', targetId: 'chart', action: 'view', effect: 'deny', userIds: ['editor'] }]))
  else if (reason === 'source') await page.evaluate(() => window.documentImageFixture.patchChart({ title: 'New author title' }))
  else if (reason === 'owner') await page.evaluate(() => window.documentImageFixture.replaceChartOwner())
  else if (reason === 'deactivate') await page.evaluate(() => window.documentImageFixture.deactivate())
  else if (reason === 'theme') await page.evaluate(() => window.documentImageFixture.dark(true))
  else await page.setViewportSize({ width: 1200, height: 720 })
  await expect(chartTooltip()).toBeHidden()
  assert.equal(await page.evaluate(() => window.documentImageFixture.chartHover()), undefined)
  if (reason === 'composition') await input().evaluate(element => element.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '' })))
  if (reason === 'deactivate') await page.evaluate(() => window.documentImageFixture.reactivate())
  await page.waitForFunction(() => window.documentImageFixture.ready())
  const after = (await model()).charts
  if (reason === 'source') assert.equal(after[0].title, 'New author title')
  else assert.deepEqual(after, before)
  if (!['source', 'permission', 'owner'].includes(reason)) assert.deepEqual(await page.evaluate(() => window.documentImageFixture.history()), history)
}, 60_000)

test('the Draw tab creates and erases one editable stroke per pointer gesture', async () => {
  await page.goto(baseURL + '?drawings&ribbon=classic', { waitUntil: 'domcontentloaded' })
  await page.waitForFunction(() => window.documentImageFixture?.ready())
  await page.getByRole('tab', { name: '绘图', exact: true }).click()
  await page.getByRole('button', { name: '笔', exact: true }).first().click()
  const viewport = await page.getByRole('region', { name: '文档画布编辑区' }).boundingBox()
  assert.ok(viewport)
  const left = viewport.x + viewport.width / 2, top = viewport.y + 180
  const history = await page.evaluate(() => window.documentImageFixture.history())
  await page.mouse.move(left, top); await page.mouse.down()
  await page.mouse.move(left + 95, top + 42, { steps: 12 }); await page.mouse.up()
  const ink = async () => (await model()).shapes.filter(shape => shape.source.kind === 'custom'
    && shape.source.geometry.guides.some(guide => guide.name === 'OfficeStudioFreehand'))
  await expect.poll(async () => (await ink()).length).toBe(1)
  assert.equal((await ink())[0].placement.positionV.relativeFrom, 0)
  assert.equal((await page.evaluate(() => window.documentImageFixture.history())).undo, history.undo + 1)
  await page.waitForFunction(() => window.documentImageFixture?.ready())
  await page.getByRole('button', { name: '橡皮擦', exact: true }).click()
  await page.mouse.move(left + 25, top - 20); await page.mouse.down()
  await page.mouse.move(left + 25, top + 35); await page.mouse.up()
  await expect.poll(async () => (await ink()).length).toBe(0)
  assert.equal((await page.evaluate(() => window.documentImageFixture.history())).undo, history.undo + 2)
  await page.evaluate(() => window.documentImageFixture.undo())
  await expect.poll(async () => (await ink()).length).toBe(1)
  await input().press('Escape')
}, 60_000)

test.each([false, true])('real Canvas mixed drawings copy, cut, undo, paste and public reopen preserve editable authors, grouped=%s', async group => {
  await page.goto(baseURL + '?drawings&ribbon=' + (group ? 'grid' : 'classic'), { waitUntil: 'domcontentloaded' })
  await page.waitForFunction(() => window.documentImageFixture?.ready())
  await clickDrawing('shape', 'shape')
  await expect(page.getByRole('tab', { name: '形状格式', exact: true })).toHaveAttribute('aria-selected', 'true')
  await clickDrawing('image', 'image', true); await clickDrawing('chart', 'chart', true)
  await expect.poll(() => page.evaluate(() => window.documentImageFixture.selectedDrawings().length)).toBe(3)
  await expect(input()).toBeFocused()
  if (group) {
    await input().press('Control+g')
    await expect.poll(async () => (await model()).drawingState?.groups.length ?? 0).toBe(1)
    await page.waitForFunction(() => window.documentImageFixture.ready())
    await clickDrawing('group', (await model()).drawingState.groups[0].id)
  }
  const before = await model(), history = await page.evaluate(() => window.documentImageFixture.history())
  const copied = await page.evaluate(() => window.documentImageFixture.clipboard('copy'))
  assert.ok(copied.html.includes('data-office-document-content=')); assert.ok(copied.html.includes('data-office-document-shapes='))
  assert.equal((copied.html.match(/<img\b/g) ?? []).length, 1)
  assert.equal((await page.evaluate(() => window.documentImageFixture.clipboard('cut'))).html, copied.html)
  await expect.poll(async () => [(await model()).shapes.length, (await model()).charts.length, (await page.evaluate(() => window.documentImageFixture.images())).length]).toEqual([0, 0, 0])
  assert.equal((await page.evaluate(() => window.documentImageFixture.history())).undo, history.undo + 1)
  await page.evaluate(() => window.documentImageFixture.undo())
  assert.deepEqual((await model()).charts[0].data, before.charts[0].data)
  await page.evaluate(() => window.documentImageFixture.redo())
  assert.equal((await model()).charts.length, 0)
  await page.evaluate(() => { window.documentImageFixture.undo(); window.documentImageFixture.select('tail', 0) })
  await input().focus()
  await page.evaluate(data => window.documentImageFixture.clipboard('paste', { 'text/plain': data.text, 'text/html': data.html }), copied)
  await expect.poll(async () => [(await model()).shapes.length, (await model()).charts.length, (await page.evaluate(() => window.documentImageFixture.images())).length]).toEqual([2, 2, 2])
  const pasted = await model(), shape = pasted.shapes.find(shape => shape.id !== 'shape'), chart = pasted.charts.find(chart => chart.id !== 'chart')
  assert.deepEqual(shape.geometry, before.shapes[0].geometry); assert.deepEqual(chart.data, before.charts[0].data)
  assert.notEqual(shape.placement.anchor.runId, before.shapes[0].placement.anchor.runId)
  assert.notEqual(chart.placement.anchor.runId, before.charts[0].placement.anchor.runId)
  assert.equal(pasted.drawingState?.groups.length ?? 0, group ? 2 : 0)
  await page.evaluate(() => window.documentImageFixture.saveAndReopen()); await page.waitForFunction(() => window.documentImageFixture.ready())
  const reopened = await model()
  assert.deepEqual(reopened.charts.map(chart => chart.id), pasted.charts.map(chart => chart.id))
  assert.deepEqual(reopened.charts.find(value => value.id === chart.id).data, chart.data)
  assert.deepEqual(reopened.shapes.find(value => value.id === shape.id).geometry, shape.geometry)
  assert.equal(reopened.drawingState?.groups.length ?? 0, group ? 2 : 0)
}, 60_000)

// Deferred Canvas/command/history drafts: no browser is launched in this phase.
test.each(['shape','chart'])('the %s middle handle resizes one axis, saves one history entry, and reopens its author transform', async kind => {
  await page.goto(baseURL+'?drawings&ribbon=grid',{waitUntil:'domcontentloaded'})
  await page.waitForFunction(()=>window.documentImageFixture?.ready())
  await clickDrawing(kind,kind)
  await page.waitForFunction(()=>window.documentImageFixture.ready())
  const authors=snapshot=>kind==='shape'?snapshot.shapes:snapshot.charts,before=authors(await model()).find(object=>object.id===kind),history=await page.evaluate(()=>window.documentImageFixture.history())
  const point=await page.evaluate(kind=>window.documentImageFixture.drawingControl(kind,kind,'e'),kind)
  await page.mouse.move(point.x,point.y)
  await expect(page.getByRole('region',{name:'文档画布编辑区'})).toHaveCSS('cursor','ew-resize')
  await page.mouse.down();await page.waitForFunction(()=>window.documentImageFixture.drawingGesture()?.handle==='e')
  await page.mouse.move(point.x+30,point.y,{steps:6});await page.mouse.up()
  await expect.poll(async()=> (await page.evaluate(()=>window.documentImageFixture.history())).undo).toBe(history.undo+1)
  const changed=authors(await model()).find(object=>object.id===kind)
  assert.ok(changed.geometry.matrix.a>before.geometry.matrix.a)
  assert.equal(changed.geometry.matrix.c,before.geometry.matrix.c);assert.equal(changed.geometry.matrix.d,before.geometry.matrix.d)
  await page.evaluate(()=>window.documentImageFixture.undo())
  assert.deepEqual(authors(await model()).find(object=>object.id===kind).geometry,before.geometry)
  await page.evaluate(()=>window.documentImageFixture.redo())
  assert.deepEqual(authors(await model()).find(object=>object.id===kind).geometry,changed.geometry)
  await page.evaluate(()=>window.documentImageFixture.saveAndReopen());await page.waitForFunction(()=>window.documentImageFixture.ready())
  assert.deepEqual(authors(await model()).find(object=>object.id===kind).geometry,changed.geometry)
},60_000)

test.each(['shape','chart'])('the %s Canvas corner defaults to proportional resizing and fixes the opposite corner without modifier keys',async kind=>{
  await page.goto(baseURL+'?drawings&ribbon=grid',{waitUntil:'domcontentloaded'})
  await page.waitForFunction(()=>window.documentImageFixture?.ready());await clickDrawing(kind,kind)
  const authors=snapshot=>kind==='shape'?snapshot.shapes:snapshot.charts,before=authors(await model()).find(object=>object.id===kind),
    history=await page.evaluate(()=>window.documentImageFixture.history()),point=await page.evaluate(kind=>window.documentImageFixture.drawingControl(kind,kind,'nw'),kind)
  await page.mouse.move(point.x,point.y);await page.mouse.down()
  await page.waitForFunction(()=>window.documentImageFixture.drawingGesture()?.handle==='nw')
  await page.mouse.move(point.x+20,point.y,{steps:6})
  assert.deepEqual(authors(await model()).find(object=>object.id===kind),before)
  await page.mouse.up();await expect.poll(async()=> (await page.evaluate(()=>window.documentImageFixture.history())).undo).toBe(history.undo+1)
  await page.waitForFunction(()=>window.documentImageFixture.ready())
  const after=authors(await model()).find(object=>object.id===kind),a=before.geometry,b=after.geometry,ratio=b.matrix.a/a.matrix.a
  assert.ok(ratio<1);assert.ok(Math.abs(b.matrix.d/a.matrix.d-ratio)<1e-8)
  // Charts keep their page offset in placement, separate from the local matrix.
  const {bottomRight}=await page.evaluate(kind=>window.documentImageFixture.drawingControl(kind,kind,'nw'),kind)
  assert.ok(Math.abs(point.bottomRight.x-bottomRight.x)<1e-8);assert.ok(Math.abs(point.bottomRight.y-bottomRight.y)<1e-8)
  await page.evaluate(()=>window.documentImageFixture.undo());assert.deepEqual(authors(await model()).find(object=>object.id===kind),before)
  await page.evaluate(()=>window.documentImageFixture.redo());assert.deepEqual(authors(await model()).find(object=>object.id===kind),after)
  await page.evaluate(()=>window.documentImageFixture.saveAndReopen());await page.waitForFunction(()=>window.documentImageFixture.ready())
  assert.deepEqual(authors(await model()).find(object=>object.id===kind).geometry,after.geometry)
},60_000)

test.each(['shape','chart','group'])('the displayed %s rotation control commits once and preserves its author transform through undo, redo and public reopen', async kind => {
  await page.goto(baseURL+'?drawings&ribbon=grid',{waitUntil:'domcontentloaded'})
  await page.waitForFunction(()=>window.documentImageFixture?.ready())
  let id=kind
  if(kind==='group') {
    await clickDrawing('shape','shape');await clickDrawing('chart','chart',true);await input().press('Control+g')
    await expect.poll(async()=> (await model()).drawingState?.groups.length??0).toBe(1)
    id=(await model()).drawingState.groups[0].id
    await page.waitForFunction(()=>window.documentImageFixture.ready())
  }
  await clickDrawing(kind,id)
  const authors=snapshot=>kind==='shape'?snapshot.shapes:kind==='chart'?snapshot.charts:snapshot.drawingState.groups,
    authorGeometry=author=>kind==='group'?author.frame:author.geometry
  if(kind==='chart') {
    const original=await page.evaluate(()=>window.documentImageFixture.drawingControl('chart','chart','rotate')),size=page.viewportSize(),
      desiredHeight=original.center.y-original.viewport.y+80
    await page.setViewportSize({...size,height:Math.round(size.height-original.viewport.height+desiredHeight)})
    await expect.poll(()=>page.evaluate(()=>window.documentImageFixture.drawingControl('chart','chart','rotate').side)).toBe('top')
  }
  const point=await page.evaluate(({kind,id})=>window.documentImageFixture.drawingControl(kind,id,'rotate'),{kind,id}),
    before=authors(await model()).find(object=>object.id===id),history=await page.evaluate(()=>window.documentImageFixture.history())
  assert.ok(point.placementCenter.x-22>=point.viewport.x+8&&point.placementCenter.x+22<=point.viewport.x+point.viewport.width-8)
  assert.ok(point.placementCenter.y-22>=point.viewport.y+8&&point.placementCenter.y+22<=point.viewport.y+point.viewport.height-8)
  await page.mouse.move(point.x,point.y)
  await expect(page.getByRole('region',{name:'文档画布编辑区'})).toHaveCSS('cursor','move')
  await page.mouse.down()
  await page.waitForFunction(()=>window.documentImageFixture.drawingGesture()?.handle==='rotate')
  await page.mouse.move(point.center.x-(point.y-point.center.y),point.center.y+(point.x-point.center.x),{steps:8})
  await page.mouse.up()
  await expect.poll(async()=> (await page.evaluate(()=>window.documentImageFixture.history())).undo).toBe(history.undo+1)
  const changed=authors(await model()).find(object=>object.id===id)
  assert.notDeepEqual(authorGeometry(changed),authorGeometry(before))
  assert.ok(Math.abs(authorGeometry(changed).matrix.b-authorGeometry(before).matrix.b)>.5)
  assert.equal(await page.evaluate(()=>window.documentImageFixture.drawingGesture()),undefined)
  await page.evaluate(()=>window.documentImageFixture.undo())
  assert.deepEqual(authorGeometry(authors(await model()).find(object=>object.id===id)),authorGeometry(before))
  await page.evaluate(()=>window.documentImageFixture.redo())
  assert.deepEqual(authorGeometry(authors(await model()).find(object=>object.id===id)),authorGeometry(changed))
  await page.evaluate(()=>window.documentImageFixture.saveAndReopen());await page.waitForFunction(()=>window.documentImageFixture.ready())
  assert.deepEqual(authorGeometry(authors(await model()).find(object=>object.id===id)),authorGeometry(changed))
},60_000)

test.each(['escape','pointercancel','capture','source','deactivate'])('rotation cancellation by %s releases capture and leaves author content and history unchanged', async reason => {
  await page.goto(baseURL+'?drawings&ribbon=classic',{waitUntil:'domcontentloaded'})
  await page.waitForFunction(()=>window.documentImageFixture?.ready())
  await clickDrawing('shape','shape')
  const before=await model(),history=await page.evaluate(()=>window.documentImageFixture.history()),point=await page.evaluate(()=>window.documentImageFixture.drawingControl('shape','shape','rotate'))
  await page.mouse.move(point.x,point.y);await page.mouse.down()
  await page.waitForFunction(()=>window.documentImageFixture.drawingGesture()?.handle==='rotate')
  await page.mouse.move(point.x+40,point.y-20,{steps:4})
  const gesture=await page.evaluate(()=>window.documentImageFixture.drawingGesture())
  assert.equal(gesture.handle,'rotate')
  if(reason==='escape')await input().press('Escape')
  else if(reason==='source')await page.evaluate(()=>window.documentImageFixture.replaceSameSnapshot())
  else if(reason==='deactivate')await page.evaluate(()=>window.documentImageFixture.deactivate())
  else await page.evaluate(reason=>window.documentImageFixture.cancelDrawingPointer(reason),reason)
  if(reason==='capture'){
    await page.mouse.move(point.x + 41, point.y - 20)
    await expect.poll(()=>page.evaluate(()=>window.documentImageFixture.drawingGesture())).toBeUndefined()
  }
  await page.mouse.up()
  if(reason==='deactivate')await page.evaluate(()=>window.documentImageFixture.reactivate())
  await page.waitForFunction(()=>window.documentImageFixture.ready())
  assert.equal(await page.evaluate(()=>window.documentImageFixture.drawingGesture()),undefined)
  assert.deepEqual((await model()).shapes,before.shapes)
  assert.deepEqual(await page.evaluate(()=>window.documentImageFixture.history()),history)
  assert.equal(await page.getByRole('region',{name:'文档画布编辑区'}).evaluate((element,pointerId)=>element.hasPointerCapture(pointerId),gesture.pointerId),false)
},60_000)

test('a different pointer cancellation cannot interrupt a captured chart rotation',async()=>{
  await page.goto(baseURL+'?drawings&ribbon=classic',{waitUntil:'domcontentloaded'})
  await page.waitForFunction(()=>window.documentImageFixture?.ready());await clickDrawing('chart','chart')
  const history=await page.evaluate(()=>window.documentImageFixture.history()),point=await page.evaluate(()=>window.documentImageFixture.drawingControl('chart','chart','rotate'))
  await page.mouse.move(point.x,point.y);await page.mouse.down();await page.waitForFunction(()=>window.documentImageFixture.drawingGesture()?.handle==='rotate')
  await page.mouse.move(point.x+35,point.y-20)
  const gesture=await page.evaluate(()=>window.documentImageFixture.drawingGesture())
  await page.evaluate(()=>window.documentImageFixture.cancelDrawingPointer('pointercancel',true))
  assert.deepEqual(await page.evaluate(()=>window.documentImageFixture.drawingGesture()),gesture)
  await page.mouse.up()
  await expect.poll(async()=> (await page.evaluate(()=>window.documentImageFixture.history())).undo).toBe(history.undo+1)
},60_000)

test('a selected native image control wins hover, press and double-click over an underlying chart',async()=>{
  await page.goto(baseURL+'?drawings&ribbon=grid',{waitUntil:'domcontentloaded'})
  await page.waitForFunction(()=>window.documentImageFixture?.ready())
  await page.evaluate(()=>window.documentImageFixture.updateImage('image',{positionH:{relativeFrom:0,posOffset:400}}))
  await page.waitForFunction(()=>window.documentImageFixture.ready());await clickDrawing('image','image')
  await expect(page.getByRole('toolbar',{name:'图片操作',exact:true})).toBeVisible()
  const before=await model(),history=await page.evaluate(()=>window.documentImageFixture.history()),point=await page.evaluate(()=>window.documentImageFixture.imageControl('w')),
    viewport=page.getByRole('region',{name:'文档画布编辑区'})
  await page.mouse.move(point.x,point.y);await expect(viewport).toHaveCSS('cursor','ew-resize')
  await viewport.evaluate((element,point)=>element.dispatchEvent(new MouseEvent('dblclick',{bubbles:true,clientX:point.x,clientY:point.y})),point)
  await expect(page.getByRole('dialog',{name:'编辑图表',exact:true})).toHaveCount(0)
  await page.mouse.down();await page.waitForFunction(()=>window.documentImageFixture.drawingGesture()?.handle==='w')
  await page.mouse.move(point.x-20,point.y,{steps:4});assert.deepEqual((await model()).charts,before.charts)
  await page.mouse.up();await expect.poll(async()=> (await page.evaluate(()=>window.documentImageFixture.history())).undo).toBe(history.undo+1)
  assert.deepEqual((await model()).charts,before.charts)
},60_000)
