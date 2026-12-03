import { expect, test, type Page } from '@playwright/test'
import { writeFileSync } from 'node:fs'
import path from 'node:path'
async function observeChartPointer(page: Page) {
  await page.evaluate(async () => {
    const resource=performance.getEntriesByType('resource').find(entry=>/\/features\/charts\/echarts-renderer(?:\.ts)?(?:\?|$)/.test(entry.name))!
    if(!resource)throw new Error('Runtime renderer URL was not recorded')
    const { EChartsCanvasRenderer }=await import(resource.name)
    const records: unknown[]=[]; Object.assign(window,{chartObservedPointer:records})
    const identities=new WeakMap<object,number>();let serial=0
    const identity=(owner:object)=>{if(!identities.has(owner))identities.set(owner,++serial);return identities.get(owner)}
    for(const method of ['render','updatePointer','getPivotAxisHit','getTitleHit','getElementHit','getPlotAreaHit','getLegendHit']) {
      const original=EChartsCanvasRenderer.prototype[method]
      EChartsCanvasRenderer.prototype[method]=function(...args:unknown[]) {
        const before=this.charts.get(args[0]), oldVersion=before?.sourceVersion, signature=before?.pointerSignature
        const result=original.apply(this,args),entry=this.charts.get(args[0])
        records.push({time:performance.now(),method,owner:identity(this),oldVersion,version:entry?.sourceVersion,signatureChanged:signature!==entry?.pointerSignature,
          point:method==='render'?undefined:args[1],hit:method.startsWith('get')?Boolean(result):undefined,
          stack:new Error().stack?.split('\n').slice(2,7)})
        return result
      }
    }
    for(const event of ['pointermove','pointerout','pointerleave','focusout','scroll'])document.addEventListener(event,(value:Event)=>{
      const eventValue=value as PointerEvent,target=eventValue.target as Element
      if(event==='scroll'||event==='pointermove'||target?.closest?.('.chart-object'))records.push({time:performance.now(),event,x:eventValue.clientX,y:eventValue.clientY,
        target:target?.className,related:(eventValue.relatedTarget as Element)?.className,scrollY})
    },true)
  })
}
test.afterEach(async({page},testInfo)=>{
  const result=await page.evaluate(()=>({calls:(window as any).chartObservedPointer,html:{scrollY,scrollHeight:document.documentElement.scrollHeight},charts:[...document.querySelectorAll('.chart-hitbox')].map(e=>({id:e.getAttribute('data-chart-id'),version:e.getAttribute('data-source-version'),rect:e.getBoundingClientRect().toJSON(),class:e.className}))})).catch(error=>({error:String(error)}))
  writeFileSync(path.resolve('test-results/unified-validation-2026-12-03/chart-zoom-original-observed.json'),JSON.stringify({status:testInfo.status,result},null,2)+'\n')
})


test('hover at worksheet zoom/scroll changes only the raster and pointer cancellation discards a drag draft', async ({ page }) => {
  await page.setViewportSize({ width: 1440, height: 900 })
  await page.addInitScript(()=>performance.setResourceTimingBufferSize(10000))
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  await observeChartPointer(page)
  await page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('A1:B4').setValues([['Date', 'Units'], [59, 10], [60, 20], [63, 30]])
    await sheet.insertChart(sheet.newChart('line').setSource('A1:B4').setValueFields([1]).setUseDateAxis(true)
      .setAbsolutePosition(120, 100).setSize(420, 280).setTitle('Pointer draft')
      .setAxisPointer({ indicatorLineColor: 'red', indicatorLineType: 'dashed', indicatorLabelColor: 'navy', indicatorLabelTextColor: 'white' }).build())
  })
  const hitbox = page.getByRole('button', { name: 'Pointer draft', exact: true })
  await expect(hitbox).toHaveAttribute('data-rendered', 'true')
  const slider = page.getByRole('slider', { name: '工作表缩放' })
  await slider.press('Home')
  for (let index = 0; index < 14; index++) await slider.press('ArrowRight')
  await expect(slider).toHaveAttribute('aria-valuenow', '150')
  await page.locator('.canvas-scroll').evaluate(element => { element.scrollLeft = 60; element.scrollTop = 40 })
  await expect.poll(() => hitbox.evaluate(element => Math.round(element.getBoundingClientRect().width))).toBe(630)
  const snapshot = async () => page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), workbook = officeAPI.getActiveWorkbook()!, chart = workbook.getActiveSheet()!.getCharts()[0]!
    const info = chart.getInfo(), plot = chart.getLayout().plot
    return { contents: JSON.stringify(workbook.save()), revision: info.revision, position: info.position,
      plot: { x: plot.x - info.position.x, y: plot.y - info.position.y, width: plot.width, height: plot.height } }
  })
  const before = await snapshot(), bounds = (await hitbox.boundingBox())!, version = Number(await hitbox.getAttribute('data-source-version'))
  const pointer = { x: bounds.x + (before.plot.x + before.plot.width / 3) * 1.5,
    y: bounds.y + (before.plot.y + before.plot.height / 2) * 1.5 }
  await page.mouse.move(pointer.x, pointer.y)
  await expect.poll(async () => Number(await hitbox.getAttribute('data-source-version'))).toBeGreaterThan(version)
  expect((await snapshot()).contents).toBe(before.contents)
  expect((await snapshot()).revision).toBe(before.revision)
  const hoverVersion = Number(await hitbox.getAttribute('data-source-version'))
  await page.mouse.move(10, 10)
  await expect.poll(async () => Number(await hitbox.getAttribute('data-source-version'))).toBeGreaterThan(hoverVersion)
  await page.mouse.move(pointer.x, pointer.y)
  await page.mouse.down()
  await page.mouse.move(pointer.x + 60, pointer.y + 30)
  await page.evaluate(() => window.dispatchEvent(new PointerEvent('pointercancel')))
  await page.mouse.up()
  await expect.poll(async () => (await snapshot()).position).toEqual(before.position)
  expect((await snapshot()).contents).toBe(before.contents)
  await expect(page.locator('.chart-render-error')).toHaveCount(0)
})

