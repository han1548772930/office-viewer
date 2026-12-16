import { expect, test, type Page } from '@playwright/test'
import { evaluateWorkbench } from './helpers/workbench-runtime'

// Deferred real UI/Worker/native-file drafts; execute in the final browser queue.
declare global { interface Window { __docsChartLock?: { dispose(): void }; __docsChartAccessorReads?: number;
  __docsChartDataService?: { dispose(): void };
  __docsChartDataProbe?: { received: number; terminated: number; released: number; release(): boolean } } }
const ribbon = (page: Page) => page.getByTestId('workbench-ribbon')
const input = (page: Page) => page.getByLabel('文档文字输入', { exact: true })
const inserting = (page: Page) => page.getByRole('dialog', { name: '插入图表', exact: true })
const editing = (page: Page) => page.getByRole('dialog', { name: '编辑图表', exact: true })
const dataGrid = (page: Page) => page.getByRole('dialog', { name: '编辑图表数据', exact: true })

async function seed(page: Page, variant: 'classic' | 'grid') {
  await evaluateWorkbench(page, ({ officeAPI }, variant) => {
    officeAPI.setRibbonType(variant)
    const document = officeAPI.getActiveDocument()!, first = document.getModel().blocks.find(block => block.type === 'paragraph')!
    if (!first) throw new Error('Expected a real document paragraph')
    const start = { blockId: first.id, offset: 0 }, end = { ...start, offset: first.runs.map(run => run.text).join('').length }
    document.executeCommand({ id: 'doc.command.insert-text', text: 'Chart source text' }, { anchor: start, focus: end })
    const point = { blockId: first.id, offset: 6 }
    document.setInputSelection({ anchor: point, focus: point })
  }, variant)
  await expect(ribbon(page)).toBeVisible()
}
async function snapshot(page: Page) {
  return evaluateWorkbench(page, ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!
    return JSON.parse(JSON.stringify({ model: document.getModel(), undo: studio.editor.history.units[document.id]?.undo.length ?? 0 }))
  })
}
async function openFromRibbon(page: Page) {
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '图表', exact: true }).click()
  await expect(inserting(page)).toBeVisible()
}
async function insertDefault(page: Page) {
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!
    .executeChartUiCommand('doc.operation.open-doc-chart-insert-dialog'))).toBe(true)
  await expect(inserting(page)).toBeVisible()
  const apply = inserting(page).getByRole('button', { name: /^插\s*入$/ })
  await expect(apply).toBeEnabled(); await apply.click(); await expect(inserting(page)).toBeHidden()
  return evaluateWorkbench(page, ({ officeAPI }) => {
    const chart = officeAPI.getActiveDocument()!.getCharts().at(-1)!
    return { chartId: chart.getChartId(), drawingId: chart.getDrawingId() }
  })
}

async function holdNativeChartDataResult(page: Page) {
  await evaluateWorkbench(page, async ({ studio }) => {
    const entry = performance.getEntriesByType('resource').find(({ name }) => /\/api\/office-platform-services\.ts(?:\?|$)/.test(name))
    if (!entry) throw new Error('Expected the production platform service registry')
    const services = await import(entry.name) as typeof import('../../packages/office-studio/src/api/office-platform-services')
    const pending: Array<{ worker: Worker; event: MessageEvent; handler: Worker['onmessage'] }> = []
    const probe = { received: 0, terminated: 0, released: 0, release() {
      const result = pending.shift()
      if (!result) return false
      probe.released++; result.handler?.call(result.worker, result.event); return true
    } }
    window.__docsChartDataProbe = probe
    window.__docsChartDataService = studio.provideService(services.OFFICE_PLATFORM_SERVICES.auxiliaryWorker, request => {
      const worker = new Worker(request.url, request.options)
      if (request.kind !== 'documentChartData') return worker
      const terminate = worker.terminate.bind(worker)
      worker.terminate = () => { probe.terminated++; terminate() }
      // Parse and transfer with the production Worker. Hold only delivery of
      // its native result so pending/cancel/late-response UI behavior is stable.
      worker.addEventListener('message', event => {
        event.stopImmediatePropagation(); probe.received++
        pending.push({ worker, event, handler: worker.onmessage })
      })
      return worker
    })
  })
}
async function openLargeChartDefaults(page: Page, invalid = false) {
  expect(await evaluateWorkbench(page, ({ officeAPI }, invalid) => {
    const tableText = invalid ? 'X'.repeat(65_537) + '\tValue\nA\t1'
      : 'Category\tValue\n' + Array.from({ length: 64 }, (_, index) => `Category ${index}: ${'x'.repeat(1024)}\t${index + 1}`).join('\n')
    if (tableText.length <= 64 * 1024) throw new Error('Expected the production Worker dispatch path')
    return officeAPI.getActiveDocument()!.executeChartUiCommand('doc.operation.open-doc-chart-insert-dialog', { defaultTableText: tableText })
  }, invalid)).toBe(true)
  await expect(inserting(page)).toBeVisible()
}

type ChartContextMount = 'quick-current' | 'quick-below' | 'content-below' | 'context-current' | 'context-below'
async function seedContext(page: Page, variant: 'classic' | 'grid', mount: ChartContextMount) {
  await seed(page, variant)
  return evaluateWorkbench(page, ({ officeAPI }, mount) => {
    const document = officeAPI.getActiveDocument()!
    let paragraph = document.getModel().blocks.find(block => block.type === 'paragraph')!
    if (mount === 'quick-current' || mount === 'context-current') {
      const start = { blockId: paragraph.id, offset: 0 }, end = { ...start, offset: paragraph.runs.map(run => run.text).join('').length }
      document.executeCommand({ id: 'doc.command.insert-text', text: '' }, { anchor: start, focus: end })
    } else {
      document.appendParagraph('Terminal chart source')
      paragraph = document.getModel().blocks.at(-1)!
      if (paragraph.type !== 'paragraph') throw new Error('Expected the appended terminal paragraph')
    }
    const text = mount === 'quick-current' || mount === 'context-current' ? '' : 'Terminal chart source'
    const point = { blockId: paragraph.id, offset: text.length }
    document.setInputSelection({ anchor: point, focus: point })
    return { paragraphId: paragraph.id, text }
  }, mount)
}
async function rightClickParagraph(page: Page, paragraphId: string) {
  let point: { x: number; y: number } | undefined
  await expect.poll(async () => {
    point = await page.evaluate(paragraphId => {
      type Component = { type?: { __name?: string }; parent?: Component | null; setupState?: { zoom?: number;
        canvasRef?: { getLayout?(): { width: number; lines: Array<{ x: number; y: number; height: number; target: { blockId: string } }> } } } }
      const root = document.querySelector<HTMLElement>('.document-workbench') as (HTMLElement & { __vueParentComponent?: Component }) | null
      let component = root?.__vueParentComponent
      while (component && component.type?.__name !== 'DocumentWorkbench') component = component.parent ?? undefined
      const state = component?.setupState, layout = state?.canvasRef?.getLayout?.(), viewport = root?.querySelector<HTMLElement>('.document-scroll')
      const line = layout?.lines.find(line => line.target.blockId === paragraphId)
      if (!layout || !viewport || !line) return undefined
      const ratio = (state?.zoom ?? 100) / 100, bounds = viewport.getBoundingClientRect()
      const centered = Math.max(0, (viewport.clientWidth - layout.width * ratio) / 2)
      const x = bounds.left + centered + (line.x + 2) * ratio - viewport.scrollLeft
      const y = bounds.top + (line.y + line.height / 2) * ratio - viewport.scrollTop
      return x >= bounds.left && x < bounds.right && y >= bounds.top && y < bounds.bottom ? { x, y } : undefined
    }, paragraphId)
    return point
  }).toBeDefined()
  if (!point) throw new Error('Expected the selected paragraph in the real Canvas viewport')
  await page.mouse.click(point.x, point.y, { button: 'right' })
}
async function openContextChart(page: Page, mount: ChartContextMount, paragraphId: string) {
  if (mount === 'quick-current' || mount === 'quick-below') {
    await page.getByRole('button', { name: mount === 'quick-current' ? '空段落插入' : '段落操作', exact: true }).click()
    await page.getByRole('menuitem').filter({ hasText: mount === 'quick-current' ? /^插入$/ : /^在段落下方插入$/ }).hover()
  } else if (mount === 'content-below') {
    await page.getByRole('button', { name: '在下方插入内容', exact: true }).click()
  } else {
    await rightClickParagraph(page, paragraphId)
    await page.getByRole('menuitem').filter({ hasText: mount === 'context-current' ? /^插入内容$/ : /^在下方插入$/ }).hover()
  }
  const chart = page.getByRole('menuitem', { name: '图表', exact: true })
  await expect(chart).toBeEnabled(); await chart.click()
}

test.beforeEach(async ({ page }) => {
  await page.setViewportSize({ width: 1800, height: 1000 })
  page.on('pageerror', error => console.error(error.stack ?? error.message))
  await page.goto('/')
  await page.getByRole('tab', { name: '文档', exact: true }).click()
  await expect(page.getByRole('region', { name: '文档画布编辑区', exact: true })).toBeVisible()
})
test.afterEach(async ({ page }) => {
  await evaluateWorkbench(page, () => { window.__docsChartDataService?.dispose(); delete window.__docsChartDataService; delete window.__docsChartDataProbe })
})

for (const variant of ['classic', 'grid'] as const) {
  test(`${variant} Ribbon opens the centered chart dialog directly and Escape restores Canvas focus without history`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page)
    await openFromRibbon(page)
    await expect.poll(async () => {
      const box = await inserting(page).boundingBox()
      return box && box.width <= 1201 ? Math.abs(box.x + box.width / 2 - 900) : Infinity
    }).toBeLessThan(3)
    expect(await snapshot(page)).toEqual(before)
    await page.keyboard.press('Escape')
    await expect(inserting(page)).toBeHidden(); await expect(input(page)).toBeFocused()
    expect(await snapshot(page)).toEqual(before)
  })

  test(`${variant} insert uses 480×320 geometry and an independent paragraph in one undoable edit`, async ({ page }) => {
    await seed(page, variant)
    const before = await snapshot(page), ids = await insertDefault(page), applied = await snapshot(page)
    expect(applied.undo).toBe(before.undo + 1)
    const chart = applied.model.charts.at(-1)
    expect(chart.geometry).toMatchObject({ width: 480, height: 320 })
    expect(chart.data).toEqual({ fields: ['Category', 'Value'], records: [['A', 12], ['B', 18], ['C', 9]] })
    const paragraph = applied.model.blocks.find((block: { id: string }) => block.id === chart.placement.anchor.paragraphId)
    expect(paragraph.runs.map((run: { text: string }) => run.text).join('')).toBe('\uFFFC')
    expect(applied.model.blocks.map((block: { runs: Array<{ text: string }> }) => block.runs.map(run => run.text).join('')).join('')).toContain('Chart \uFFFCsource text')
    expect(ids.chartId).toBeTruthy(); expect(ids.drawingId).toBeTruthy()
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())).toBe(true)
    expect((await snapshot(page)).model).toEqual(before.model)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.redo())).toBe(true)
    expect((await snapshot(page)).model).toEqual(applied.model)
  })
}

for (const variant of ['classic', 'grid'] as const) for (const mount of [
  'quick-current', 'quick-below', 'content-below', 'context-current', 'context-below',
] as const) {
  test(`${variant} ${mount} chart menu cancels cleanly and applies one edit at its captured paragraph`, async ({ page }) => {
    const source = await seedContext(page, variant, mount), before = await snapshot(page)
    await openContextChart(page, mount, source.paragraphId)
    await expect(inserting(page)).toBeVisible(); expect(await snapshot(page)).toEqual(before)
    await inserting(page).getByRole('button', { name: '关闭', exact: true }).click()
    await expect(inserting(page)).toBeHidden(); await expect(input(page)).toBeFocused()
    expect(await snapshot(page)).toEqual(before)

    await openContextChart(page, mount, source.paragraphId)
    await expect(inserting(page)).toBeVisible()
    const apply = inserting(page).getByRole('button', { name: /^插\s*入$/ })
    await expect(apply).toBeEnabled(); await apply.click(); await expect(inserting(page)).toBeHidden()
    const applied = await snapshot(page), chart = applied.model.charts.at(-1)
    const sourceIndex = applied.model.blocks.findIndex((block: { id: string }) => block.id === source.paragraphId)
    const chartIndex = applied.model.blocks.findIndex((block: { id: string }) => block.id === chart.placement.anchor.paragraphId)
    expect(applied.undo).toBe(before.undo + 1)
    expect(applied.model.blocks[chartIndex].runs.map((run: { text: string }) => run.text).join('')).toBe('\uFFFC')
    if (mount === 'quick-current' || mount === 'context-current') {
      expect(chart.placement.anchor.paragraphId).toBe(source.paragraphId)
      expect(applied.model.blocks.length).toBe(before.model.blocks.length)
    } else {
      expect(chartIndex).toBe(sourceIndex + 1)
      expect(applied.model.blocks[sourceIndex].runs.map((run: { text: string }) => run.text).join('')).toBe(source.text)
      expect(applied.model.blocks.length).toBe(before.model.blocks.length + 1)
    }
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())).toBe(true)
    expect((await snapshot(page)).model).toEqual(before.model)
    expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.redo())).toBe(true)
    expect((await snapshot(page)).model).toEqual(applied.model)
  })
}

for (const change of ['selection', 'parameters', 'accessor', 'model', 'user'] as const) {
  test(`a ${change} change in BeforeCommandExecute cannot redirect a real chart context menu`, async ({ page }) => {
    const source = await seedContext(page, 'grid', 'quick-current')
    await evaluateWorkbench(page, ({ officeAPI, studio }, change) => {
      window.__docsChartAccessorReads = 0
      if (change === 'selection') {
        const document = officeAPI.getActiveDocument()!, paragraph = document.getModel().blocks.find(block => block.type === 'paragraph')!
        document.appendParagraph('Observer paragraph')
        const point = { blockId: paragraph.id, offset: 0 }; document.setInputSelection({ anchor: point, focus: point })
      }
      studio.events.addEvent('BeforeCommandExecute', event => {
        if (event.id !== 'doc.operation.open-doc-chart-insert-dialog') return
        const document = officeAPI.getActiveDocument()!
        if (change === 'selection') {
          const paragraph = document.getModel().blocks.find(block => block.type === 'paragraph')!
          const second = document.getModel().blocks.find(block => block.type === 'paragraph' && block.id !== paragraph.id)
          if (!second) throw new Error('Expected the preexisting observer paragraph')
          const point = { blockId: second.id, offset: 0 }; document.setInputSelection({ anchor: point, focus: point })
        } else if (change === 'parameters') (event.params as { defaultChartType?: number }).defaultChartType = 2
        else if (change === 'accessor') Object.defineProperty(event.params, 'defaultChartType', {
          enumerable: true, get() { window.__docsChartAccessorReads = (window.__docsChartAccessorReads ?? 0) + 1; return 2 },
        })
        else if (change === 'model') document.appendParagraph('Observer content')
        else studio.bindAuthenticatedServerIdentity('chart-menu-observer')
      })
    }, change)
    await openContextChart(page, 'quick-current', source.paragraphId)
    await expect(inserting(page)).toBeHidden()
    expect((await snapshot(page)).model.charts?.length ?? 0).toBe(0)
    expect(await page.evaluate(() => window.__docsChartAccessorReads)).toBe(0)
  })
}

test('public defaults preserve formula-only value columns, one history and native DOCX reopen', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeChartUiCommand(
    'doc.operation.open-doc-chart-insert-dialog', { defaultChartType: 4, defaultTableText: 'Category\tAmount\nA\t=SUM(2,3)\nB\t=SUM(5,7)' }))).toBe(true)
  await expect(inserting(page)).toBeVisible()
  const apply = inserting(page).getByRole('button', { name: /^插\s*入$/ })
  await expect(apply).toBeEnabled(); await apply.click(); await expect(inserting(page)).toBeHidden()
  const result = await evaluateWorkbench(page, async ({ officeAPI, studio }) => {
    const document = officeAPI.getActiveDocument()!, chart = document.getModel().charts!.at(-1)!, undo = studio.editor.history.units[document.id].undo.length
    const file = await officeAPI.exportDocByUnitIdAsync(document.id), id = file && await officeAPI.importDocToUnitIdAsync(file), reopened = id && officeAPI.getDocument(id)
    if (!reopened) throw new Error('Expected production Worker DOCX reopen')
    return { chart, undo, reopened: reopened.getModel().charts!.at(-1)!, text: reopened.getText() }
  })
  expect(result.undo).toBe(before.undo + 1); expect(result.chart.valueFields).toEqual([1])
  expect(result.chart.data.records).toEqual([['A', 5], ['B', 12]])
  expect(result.chart.data.cells['1:1']).toMatchObject({ formula: '=SUM(2,3)', cachedDataType: 'number' })
  expect(result.reopened.data).toEqual(result.chart.data)
  expect(result.reopened.geometry).toMatchObject({ width: 480, height: 320 }); expect(result.text).toContain('source text')
})

test('canonical edit routes to the real data tab and button; legacy reuses the same draft', async ({ page }) => {
  await seed(page, 'grid')
  const ids = await insertDefault(page), before = await snapshot(page)
  expect(await evaluateWorkbench(page, ({ officeAPI }, ids) => officeAPI.getActiveDocument()!.executeChartUiCommand(
    'doc.operation.open-doc-chart-editor-dialog', { ...ids, route: { tab: 'data' } }), ids)).toBe(true)
  await expect(editing(page)).toBeVisible()
  await expect(editing(page).getByRole('tab', { name: '数据', exact: true })).toHaveAttribute('aria-selected', 'true')
  const open = editing(page).getByRole('button', { name: '编辑数据表', exact: true })
  await expect(open).toBeFocused()
  expect(await evaluateWorkbench(page, ({ officeAPI }, ids) => officeAPI.getActiveDocument()!.executeChartUiCommand(
    'doc.operation.open-chart-editor', { chartId: ids.drawingId, route: { tab: 'data' } }), ids)).toBe(true)
  await expect(editing(page)).toHaveCount(1)
  await editing(page).getByRole('button', { name: '关闭', exact: true }).click()
  await expect(editing(page)).toBeHidden(); await expect(input(page)).toBeFocused()
  expect(await snapshot(page)).toEqual(before)
})

test('IME composition prevents chart dismissal until the current input finishes', async ({ page }) => {
  await seed(page, 'classic'); await openFromRibbon(page)
  const before = await snapshot(page)
  await inserting(page).getByRole('tab', { name: '数据', exact: true }).click()
  const field = inserting(page).getByRole('textbox', { name: '字段名称', exact: true })
  await field.focus()
  await field.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '测' })))
  await expect(inserting(page).getByRole('button', { name: '关闭', exact: true })).toBeDisabled()
  await page.keyboard.press('Escape'); await expect(inserting(page)).toBeVisible()
  await field.evaluate(node => node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '测' })))
  await inserting(page).getByRole('button', { name: '关闭', exact: true }).click()
  await expect(inserting(page)).toBeHidden(); await expect(input(page)).toBeFocused()
  expect(await snapshot(page)).toEqual(before)
})

test('the nested data sheet keeps the parent dialog open and returns focus to its owning button', async ({ page }) => {
  await seed(page, 'grid'); await openFromRibbon(page)
  const before = await snapshot(page)
  await inserting(page).getByRole('tab', { name: '数据', exact: true }).click()
  const open = inserting(page).getByRole('button', { name: '编辑数据表', exact: true })
  await expect(open).toBeEnabled(); await open.click(); await expect(dataGrid(page)).toBeVisible()
  await expect(inserting(page).getByRole('button', { name: '关闭', exact: true })).toBeDisabled()
  await dataGrid(page).getByRole('button', { name: /^取\s*消$/ }).click()
  await expect(dataGrid(page)).toBeHidden(); await expect(inserting(page)).toBeVisible(); await expect(open).toBeFocused()
  await inserting(page).getByRole('button', { name: '关闭', exact: true }).click()
  await expect(inserting(page)).toBeHidden(); expect(await snapshot(page)).toEqual(before)
})

test('canceling or locking the canonical insert prevents both public and Ribbon opening', async ({ page }) => {
  await seed(page, 'grid')
  const before = await snapshot(page)
  await evaluateWorkbench(page, ({ studio }) => studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === 'doc.operation.open-doc-chart-insert-dialog') event.cancel = true
  }))
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeChartUiCommand('doc.operation.open-doc-chart-insert-dialog'))).toBe(false)
  await ribbon(page).getByRole('tab', { name: '插入', exact: true }).click()
  await ribbon(page).getByRole('button', { name: '图表', exact: true }).click()
  await expect(inserting(page)).toBeHidden()
  await evaluateWorkbench(page, ({ studio }) => {
    window.__docsChartLock = studio.acquireCommandLock(['doc.operation.open-chart-editor'],
      { id: 'docs-chart-alias-lock', message: '图表界面已锁定' }, { unitId: studio.activeDocumentId })
  })
  await expect(ribbon(page).getByRole('button', { name: '图表', exact: true })).toBeDisabled()
  await evaluateWorkbench(page, () => { window.__docsChartLock?.dispose(); delete window.__docsChartLock })
  await expect(ribbon(page).getByRole('button', { name: '图表', exact: true })).toBeEnabled()
  expect(await snapshot(page)).toEqual(before)
})

test('content changes retain the open chart draft and reject replacement requests', async ({ page }) => {
  await seed(page, 'grid'); await openFromRibbon(page)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.appendParagraph('Concurrent source edit'))
  await expect(inserting(page)).toBeVisible()
  await expect(inserting(page).getByRole('button', { name: /^插\s*入$/ })).toBeDisabled()
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.executeChartUiCommand(
    'doc.operation.open-doc-chart-insert-dialog', { defaultTableText: 'Replacement\tValue\nB\t99' }))).toBe(false)
  await expect(inserting(page)).toBeVisible()
  await inserting(page).getByRole('button', { name: '关闭', exact: true }).click()
  await expect(inserting(page)).toBeHidden()
  expect((await snapshot(page)).model.charts?.length ?? 0).toBe(0)
})

test('deactivating or replacing the owning document releases the chart dialog', async ({ page }) => {
  await seed(page, 'grid'); await openFromRibbon(page)
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.setActiveKind('workbook'))
  await expect(inserting(page)).toBeHidden()
  await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.setActiveKind('document'))
  await openFromRibbon(page)
  await evaluateWorkbench(page, ({ officeAPI }) => {
    const document = officeAPI.getActiveDocument()!, saved = document.save()
    officeAPI.disposeUnit(document.id); officeAPI.createDocument(saved)
  })
  await expect(inserting(page)).toBeHidden(); await expect(ribbon(page)).toBeVisible()
})

test('a real large-default Worker keeps Apply disabled until its native result is accepted, then inserts one history entry', async ({ page }) => {
  await seed(page, 'grid'); await holdNativeChartDataResult(page)
  const before = await snapshot(page)
  await openLargeChartDefaults(page)
  const apply = inserting(page).getByRole('button', { name: /^插\s*入$/ })
  await expect.poll(() => page.evaluate(() => window.__docsChartDataProbe?.received)).toBe(1)
  await expect(apply).toBeDisabled(); await expect(inserting(page).getByRole('alert').filter({ hasText: '正在读取图表默认数据' })).toBeVisible()
  expect(await snapshot(page)).toEqual(before)
  expect(await page.evaluate(() => window.__docsChartDataProbe?.release())).toBe(true)
  await expect(apply).toBeEnabled(); await apply.click(); await expect(inserting(page)).toBeHidden()
  const after = await snapshot(page), chart = after.model.charts.at(-1)
  expect(after.undo).toBe(before.undo + 1); expect(chart.data.records).toHaveLength(64)
  expect(chart.data.records[0][1]).toBe(1); expect(chart.data.records.at(-1)[1]).toBe(64)
  expect(await page.evaluate(() => window.__docsChartDataProbe?.terminated)).toBe(1)
  expect(await evaluateWorkbench(page, ({ officeAPI }) => officeAPI.getActiveDocument()!.undo())).toBe(true)
  expect((await snapshot(page)).model).toEqual(before.model)
})

test('closing a pending real Worker retires it and a queued late result cannot populate a newly opened chart draft', async ({ page }) => {
  await seed(page, 'classic'); await holdNativeChartDataResult(page)
  const before = await snapshot(page)
  await openLargeChartDefaults(page)
  await expect.poll(() => page.evaluate(() => window.__docsChartDataProbe?.received)).toBe(1)
  await inserting(page).getByRole('button', { name: '关闭', exact: true }).click()
  await expect(inserting(page)).toBeHidden(); await expect(input(page)).toBeFocused()
  expect(await page.evaluate(() => window.__docsChartDataProbe?.terminated)).toBe(1)
  expect(await snapshot(page)).toEqual(before)
  await openLargeChartDefaults(page)
  await expect.poll(() => page.evaluate(() => window.__docsChartDataProbe?.received)).toBe(2)
  expect(await page.evaluate(() => window.__docsChartDataProbe?.release())).toBe(true)
  const apply = inserting(page).getByRole('button', { name: /^插\s*入$/ })
  await expect(apply).toBeDisabled(); expect(await snapshot(page)).toEqual(before)
  expect(await page.evaluate(() => window.__docsChartDataProbe?.release())).toBe(true)
  await expect(apply).toBeEnabled()
  await inserting(page).getByRole('button', { name: '关闭', exact: true }).click(); await expect(inserting(page)).toBeHidden()
  expect(await snapshot(page)).toEqual(before)
})

test('a native Worker validation error keeps its chart draft uncommitted and a new open can recover', async ({ page }) => {
  await seed(page, 'grid'); await holdNativeChartDataResult(page)
  const before = await snapshot(page)
  await openLargeChartDefaults(page, true)
  await expect.poll(() => page.evaluate(() => window.__docsChartDataProbe?.received)).toBe(1)
  expect(await page.evaluate(() => window.__docsChartDataProbe?.release())).toBe(true)
  await expect(inserting(page).getByRole('alert').filter({ hasText: '图表数据源超出预算或字段无效' })).toBeVisible()
  await expect(inserting(page).getByRole('button', { name: /^插\s*入$/ })).toBeDisabled()
  expect(await snapshot(page)).toEqual(before)
  await inserting(page).getByRole('button', { name: '关闭', exact: true }).click(); await expect(inserting(page)).toBeHidden()
  await openLargeChartDefaults(page)
  await expect.poll(() => page.evaluate(() => window.__docsChartDataProbe?.received)).toBe(2)
  expect(await page.evaluate(() => window.__docsChartDataProbe?.release())).toBe(true)
  await expect(inserting(page).getByRole('button', { name: /^插\s*入$/ })).toBeEnabled()
  await inserting(page).getByRole('button', { name: '关闭', exact: true }).click(); await expect(inserting(page)).toBeHidden()
  expect(await snapshot(page)).toEqual(before)
})
