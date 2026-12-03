import { expect, test, type Locator, type Page } from '@playwright/test'
import { applyStatisticalSettings, chooseChartValue, openStatisticalSettings } from './helpers/chart-statistical-settings'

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
  writeFileSync(path.resolve('test-results/unified-validation-2026-12-03/chart-pointer-original-observed-third.json'),JSON.stringify({status:testInfo.status,result},null,2)+'\n')
})

// P21 workbench drafts. No server, browser, screenshot or pixel check has run.
async function insertHeatmap(page: Page, title: string, configured = false) {
  await page.setViewportSize({ width: 1440, height: 900 })
  await page.addInitScript(()=>performance.setResourceTimingBufferSize(10000))
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布' })).toBeVisible()
  await observeChartPointer(page)
  await page.evaluate(async ({ name, configured }) => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('A1:C4').setValues([['Region', 'Units', 'Revenue'], ['North', 1, 2], ['South', 3, 4], ['West', 5, 6]])
    sheet.getRange('C2:C4').setNumberFormat('0.00')
    const builder = sheet.newChart('heatmap').setSource('A1:C4').setCategoryField(0).setValueFields([1, 2])
      .setAbsolutePosition(100, 100).setSize(540, 360).setTitle(name).setPalette(['#0000ff', '#ff0000'])
      .setLegend({ visible: true, position: 'bottom' }).setValueRange(0, 8).setValueUnit(' kg ')
    if (configured) builder.setVisualMapType('piecewise').setCellLabel({ visible: true, position: 'top', fontSize: 14, format: '0.000' })
    await sheet.insertChart(builder.build())
  }, { name: title, configured })
  const hitbox = page.getByRole('button', { name: title, exact: true })
  await expect(hitbox).toHaveAttribute('data-rendered', 'true')
  return hitbox
}

async function snapshot(page: Page) {
  return page.evaluate(async () => {
    const resources = performance.getEntriesByType('resource')
    const runtime = resources.find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const studio = resources.find(entry => /\/packages\/office-studio\/src\/index\.ts(?:\?|$)/.test(entry.name))!
    const adapterUrl = new URL('./features/charts/echarts-option.ts', studio.name).href
    const { officeAPI } = await import(runtime.name), { chartEChartsOption } = await import(adapterUrl)
    const workbook = officeAPI.getActiveWorkbook()!, chart = workbook.getActiveSheet()!.getCharts()[0]!
    const info = chart.getInfo(), layout = await chart.getComputedLayout(), commands = await chart.getComputedRenderCommands()
    const option = chartEChartsOption(workbook.save(), info), legend = option.officeChartPointer.geometry.heatmap.legend
    return { contents: JSON.stringify(workbook.save()), info, options: JSON.parse(JSON.stringify(chart.getOptions())), data: chart.getData(), layout,
      commands: JSON.stringify(commands), labels: commands.filter((command: { kind: string }) => command.kind === 'text').map((command: { text: string }) => command.text),
      // Adapter geometry uses local CSS pixels; public getComputedLayout uses worksheet coordinates.
      legend: { bar: legend.bar, pieces: legend.pieces, visible: legend.visible } }
  })
}

async function chartPoint(page: Page, title: string, target: 'cell' | 'colorbar') {
  const state = await snapshot(page), box = await page.getByRole('button', { name: title, exact: true }).boundingBox()
  if (!box) throw new Error('Heatmap hitbox is unavailable')
  const cell = state.layout.series[1].points.find((point: { categoryIndex: number }) => point.categoryIndex === 1)
  const bar = state.legend.bar
  if (target === 'colorbar' && !bar) throw new Error('Continuous Heatmap colorbar is unavailable')
  const x = target === 'cell' ? cell.x - state.layout.frame.x : bar.x + bar.width / 2
  const y = target === 'cell' ? cell.y - state.layout.frame.y : bar.y + bar.height / 2
  return { x: box.x + x * box.width / state.info.size.width, y: box.y + y * box.height / state.info.size.height }
}

async function openSettings(page: Page, title: string) {
  const editor = await openStatisticalSettings(page, title)
  await expect(editor).toBeVisible()
  return editor
}

async function choose(page: Page, editor: Locator, label: string, value: string) {
  await chooseChartValue(page, editor, label, value)
}

async function history(page: Page, action: 'undo' | 'redo') {
  await page.evaluate(async operation => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), workbook = officeAPI.getActiveWorkbook()!
    if (operation === 'undo') workbook.undo()
    else workbook.redo()
  }, action)
}

async function reopen(page: Page) {
  return page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), workbook = officeAPI.getActiveWorkbook()!
    const chart = officeAPI.createWorkbook({ ...workbook.save(), id: crypto.randomUUID() }, { makeCurrent: false }).getActiveSheet()!.getCharts()[0]!
    return { options: JSON.parse(JSON.stringify(chart.getOptions())), data: chart.getData(), commands: JSON.stringify(await chart.getComputedRenderCommands()) }
  })
}

test('cell and colorbar hover update the Canvas version without source, author or content-history changes', async ({ page }) => {
  const errors: string[] = []
  page.on('pageerror', error => errors.push(error.message))
  const title = 'Heatmap hover draft', hitbox = await insertHeatmap(page, title), before = await snapshot(page)
  let version = Number(await hitbox.getAttribute('data-source-version'))
  for (const target of ['cell', 'colorbar'] as const) {
    const point = await chartPoint(page, title, target)
    await page.mouse.move(point.x, point.y)
    await expect.poll(async () => Number(await hitbox.getAttribute('data-source-version'))).toBeGreaterThan(version)
    version = Number(await hitbox.getAttribute('data-source-version'))
    const after = await snapshot(page)
    expect(after.contents).toBe(before.contents)
    expect(after.data).toEqual(before.data)
    expect(after.layout).toEqual(before.layout)
    expect(after.commands).toBe(before.commands)
    await page.mouse.move(point.x, point.y)
    await expect.poll(async () => Number(await hitbox.getAttribute('data-source-version'))).toBe(version)
  }
  await expect(page.getByRole('dialog', { name: '图表设置' })).toBeHidden()
  await history(page, 'undo')
  await expect(hitbox).toHaveCount(0)
  await expect(page.locator('.chart-render-error')).toHaveCount(0)
  expect(errors).toEqual([])
})

