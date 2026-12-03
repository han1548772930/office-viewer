import { expect, test, type Locator, type Page } from '@playwright/test'

type Position = { left: number; top: number }
interface ChartFastDragProbe {
  pointerId: number
  chartId: string
  moves: Array<{ time: number; pointerId: number; x: number; y: number; captured: boolean; chartId?: string }>
  paints: Array<Position & { time: number; sourceVersion: number }>
  longTasks: Array<{ start: number; duration: number }>
  errors: string[]
  captures: Array<{ kind: 'gotpointercapture' | 'lostpointercapture'; pointerId: number; trusted: boolean; time: number }>
  startedAt?: number
}
declare global {
  interface Window {
    __chartFastDragProbe: ChartFastDragProbe
    __chartReleaseGate: { entered: boolean; release: () => void }
  }
}

async function position(object: Locator): Promise<Position> {
  return object.evaluate(element => ({ left: parseFloat((element as HTMLElement).style.left), top: parseFloat((element as HTMLElement).style.top) }))
}

async function author(page: Page) {
  return page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI, studio } = await import(resource.name), workbook = officeAPI.getActiveWorkbook()!
    const chart = workbook.getActiveSheet()!.getCharts()[0]!
    return { chart: chart.getInfo(), revision: studio.getWorkbookRevision(workbook.getId()),
      undo: studio.editor.history.units[workbook.getId()]!.undo.length,
      redo: studio.editor.history.units[workbook.getId()]!.redo.length }
  })
}

async function setup(page: Page, title: string) {
  await page.setViewportSize({ width: 1800, height: 900 })
  await page.addInitScript(() => {
    const probe: ChartFastDragProbe = { pointerId: 0, chartId: '', moves: [], paints: [], longTasks: [], errors: [], captures: [] }
    window.__chartFastDragProbe = probe
    new PerformanceObserver(entries => {
      for (const entry of entries.getEntries()) probe.longTasks.push({ start: entry.startTime, duration: entry.duration })
    }).observe({ type: 'longtask', buffered: true })
    document.addEventListener('pointerdown', event => {
      const hitbox = event.target instanceof Element ? event.target.closest<HTMLElement>('.chart-hitbox') : null
      if (hitbox && event.button === 0) { probe.pointerId = event.pointerId; probe.chartId = hitbox.dataset.chartId ?? '' }
    }, true)
    document.addEventListener('pointermove', event => {
      if (event.pointerId !== probe.pointerId || event.buttons !== 1) return
      const target = event.target instanceof Element ? event.target : null
      probe.moves.push({ time: performance.now(), pointerId: event.pointerId, x: event.clientX, y: event.clientY,
        captured: target?.hasPointerCapture(event.pointerId) ?? false, chartId: target?.closest<HTMLElement>('.chart-hitbox')?.dataset.chartId })
    }, true)
    for (const kind of ['gotpointercapture', 'lostpointercapture'] as const) document.addEventListener(kind, event => {
      if (event.pointerId === probe.pointerId) probe.captures.push({ kind, pointerId: event.pointerId, trusted: event.isTrusted, time: performance.now() })
    }, true)
    document.addEventListener('office-canvas-rendered', () => {
      const hitbox = [...document.querySelectorAll<HTMLElement>('.chart-hitbox')].find(element => element.dataset.chartId === probe.chartId)
      const object = hitbox?.closest<HTMLElement>('.chart-object')
      if (object) probe.paints.push({ time: performance.now(), left: parseFloat(object.style.left), top: parseFloat(object.style.top),
        sourceVersion: Number(hitbox!.dataset.sourceVersion) })
    })
    window.addEventListener('error', event => probe.errors.push(event.message))
  })
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  await page.evaluate(async title => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), sheet = officeAPI.getActiveWorkbook()!.getActiveSheet()!
    sheet.getRange('A1:B4').setValues([['Category', 'Units'], ['A', 10], ['B', 20], ['C', 30]])
    await sheet.insertChart(sheet.newChart('column').setSource('A1:B4').setCategoryField(0).setValueFields([1])
      .setAbsolutePosition(100, 100).setSize(460, 300).setLegend({ visible: false }).setTitle(title).build())
  }, title)
  const hitbox = page.getByRole('button', { name: title, exact: true })
  await expect(hitbox).toHaveAttribute('data-rendered', 'true')
  const object = page.locator('.chart-object').filter({ has: hitbox })
  return { hitbox, object }
}

async function begin(page: Page, hitbox: Locator) {
  const bounds = await hitbox.boundingBox()
  expect(bounds).not.toBeNull()
  const start = { x: bounds!.x + 8, y: bounds!.y + 8 }
  await page.mouse.move(start.x, start.y)
  await page.mouse.down()
  await expect.poll(async () => hitbox.evaluate(element => element.hasPointerCapture(window.__chartFastDragProbe.pointerId))).toBe(true)
  await page.evaluate(() => {
    const probe = window.__chartFastDragProbe
    probe.moves = []; probe.paints = []; probe.longTasks = []; probe.startedAt = performance.now()
  })
  return start
}

test.afterEach(async ({ page }, info) => {
  const probe = await page.evaluate(() => window.__chartFastDragProbe).catch(() => undefined)
  if (probe) await info.attach('chart-fast-drag-native-probe', { body: JSON.stringify(probe, null, 2), contentType: 'application/json' })
})

test('fast captured chart moves cross the authored rectangle while held and commit one complete position', async ({ page }) => {
  const { hitbox, object } = await setup(page, 'Fast captured chart')
  const before = await author(page), initial = await position(object), version = Number(await hitbox.getAttribute('data-source-version'))
  const start = await begin(page, hitbox)
  // One real native mouse jump leaves the original authored bounds immediately.
  // A pointerup-only correction cannot satisfy this held-preview assertion.
  await page.mouse.move(start.x + 640, start.y + 180)
  await expect.poll(() => position(object)).toEqual({ left: initial.left + 640, top: initial.top + 180 })
  expect(await author(page)).toEqual(before)
  await expect(hitbox).toHaveAttribute('data-source-version', String(version))

  const burst = Array.from({ length: 32 }, (_value, index) => ({ x: start.x + (index % 2 ? 690 : 500) + index,
    y: start.y + 90 + index * 3 }))
  for (const point of burst) await page.mouse.move(point.x, point.y)
  const last = burst.at(-1)!, expected = { left: initial.left + last.x - start.x, top: initial.top + last.y - start.y }
  await expect.poll(() => position(object)).toEqual(expected)
  expect(await author(page)).toEqual(before)
  const held = await page.evaluate(() => window.__chartFastDragProbe)
  expect(held.moves.length).toBeGreaterThan(2)
  expect(held.moves.every(move => move.pointerId === held.pointerId && move.captured && move.chartId === held.chartId)).toBe(true)
  expect(held.paints.some(paint => paint.left === expected.left && paint.top === expected.top)).toBe(true)
  await page.mouse.up()
  await expect.poll(async () => (await author(page)).chart.position).toEqual({ x: expected.left, y: expected.top })
  const applied = await author(page)
  expect(applied.undo).toBe(before.undo + 1)
  expect(applied.chart.revision).toBe(before.chart.revision + 1)
  await expect.poll(async () => hitbox.evaluate(element => element.hasPointerCapture(window.__chartFastDragProbe.pointerId))).toBe(false)
  await page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name); officeAPI.getActiveWorkbook()!.undo()
  })
  await expect.poll(async () => (await author(page)).chart.position).toEqual(before.chart.position)
  await page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name); officeAPI.getActiveWorkbook()!.redo()
  })
  await expect.poll(async () => (await author(page)).chart.position).toEqual(applied.chart.position)
  const reopened = await page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name), workbook = officeAPI.getActiveWorkbook()!
    return officeAPI.createWorkbook({ ...workbook.save(), id: crypto.randomUUID() }, { makeCurrent: false })
      .getActiveSheet()!.getCharts()[0]!.getInfo().position
  })
  expect(reopened).toEqual(applied.chart.position)
  expect((await page.evaluate(() => window.__chartFastDragProbe)).errors).toEqual([])
})

test('real capture loss and Escape discard fast held chart previews without content history', async ({ page }) => {
  const { hitbox, object } = await setup(page, 'Fast chart capture cancellation')
  const before = await author(page), initial = await position(object)
  for (const cancel of ['capture-loss', 'escape']) {
    const start = await begin(page, hitbox)
    await page.mouse.move(start.x + 650, start.y + 130)
    await expect.poll(() => position(object)).toEqual({ left: initial.left + 650, top: initial.top + 130 })
    expect(await author(page)).toEqual(before)
    if (cancel === 'capture-loss') {
      await hitbox.evaluate(element => element.releasePointerCapture(window.__chartFastDragProbe.pointerId))
      // The next native pointer event processes the pending capture release.
      await page.mouse.move(start.x + 650, start.y + 130)
    }
    else await page.keyboard.press('Escape')
    await expect.poll(() => position(object)).toEqual(initial)
    await page.mouse.up()
    expect(await author(page)).toEqual(before)
    const probe = await page.evaluate(() => window.__chartFastDragProbe)
    expect(probe.captures.some(event => event.kind === 'lostpointercapture' && event.trusted)).toBe(true)
    expect(probe.errors).toEqual([])
  }
})

test('a workbook revision cancels a fast captured preview before pointerup and preserves the unrelated edit', async ({ page }) => {
  const { hitbox, object } = await setup(page, 'Fast chart stale cancellation')
  const before = await author(page), initial = await position(object), start = await begin(page, hitbox)
  await page.mouse.move(start.x + 620, start.y + 160)
  await expect.poll(() => position(object)).toEqual({ left: initial.left + 620, top: initial.top + 160 })
  await page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name); officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('J1').setValue('Unrelated revision')
  })
  await expect.poll(() => position(object)).toEqual(initial)
  await page.mouse.up()
  const final = await author(page)
  expect(final.chart.position).toEqual(before.chart.position)
  expect(final.undo).toBe(before.undo + 1)
  expect(final.chart.revision).toBe(before.chart.revision)
  const unrelated = await page.evaluate(async () => {
    const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
    const { officeAPI } = await import(resource.name); return officeAPI.getActiveWorkbook()!.getActiveSheet()!.getRange('J1').getValue()
  })
  expect(unrelated).toBe('Unrelated revision')
  expect((await page.evaluate(() => window.__chartFastDragProbe)).errors).toEqual([])
})

for (const outcome of ['published', 'rejected'] as const) {
  test(`chart release holds the painted drop location until an update is ${outcome}`, async ({ page }) => {
    const { hitbox, object } = await setup(page, `Delayed chart drop ${outcome}`)
    const before = await author(page), initial = await position(object)
    await page.evaluate(async ({ chartId, outcome }) => {
      const resource = performance.getEntriesByType('resource').find(entry => /\/src\/runtime\.ts(?:\?|$)/.test(entry.name))!
      const { studio }: typeof import('../../examples/workbench/src/runtime') = await import(resource.name)
      const original = studio.commitChartChange
      let release!: () => void
      const wait = new Promise<void>(resolve => { release = resolve })
      const gate = window.__chartReleaseGate = { entered: false, release }
      studio.commitChartChange = async (...args: Parameters<typeof original>) => {
        if (args[1] !== 'Update chart' || args[2] !== chartId) return original.apply(studio, args)
        studio.commitChartChange = original
        gate.entered = true
        await wait
        if (outcome === 'rejected') throw new Error('Chart drop rejected by test')
        return original.apply(studio, args)
      }
    }, { chartId: await hitbox.getAttribute('data-chart-id'), outcome })

    const start = await begin(page, hitbox)
    const drop = { left: initial.left + 640, top: initial.top + 145 }
    await page.mouse.move(start.x + 640, start.y + 145)
    await expect.poll(() => position(object)).toEqual(drop)
    const beforeRelease = await page.evaluate(() => performance.now())
    await page.mouse.up()
    await expect.poll(() => page.evaluate(() => window.__chartReleaseGate.entered)).toBe(true)
    try {
      await expect(hitbox).toHaveAttribute('aria-busy', 'true')
      expect(await hitbox.evaluate(element => element.hasPointerCapture(window.__chartFastDragProbe.pointerId))).toBe(false)
      const frames = await page.evaluate(async releaseTime => {
        for (let frame = 0; frame < 4; frame++) await new Promise<number>(resolve => requestAnimationFrame(resolve))
        return window.__chartFastDragProbe.paints.filter(paint => paint.time >= releaseTime)
      }, beforeRelease)
      expect(frames.length).toBeGreaterThan(0)
      for (const { left, top } of frames) expect({ left, top }).toEqual(drop)
      expect(await position(object)).toEqual(drop)
      expect(await author(page)).toEqual(before)
    } finally {
      await page.evaluate(() => window.__chartReleaseGate.release())
    }
    const expected = outcome === 'published' ? drop : initial
    await expect(hitbox).toHaveAttribute('aria-busy', 'false')
    await expect.poll(() => position(object)).toEqual(expected)
    const after = await author(page)
    expect(after.chart.position).toEqual({ x: expected.left, y: expected.top })
    expect(after.undo).toBe(before.undo + (outcome === 'published' ? 1 : 0))
    if (outcome === 'published') {
      const paints = await page.evaluate(releaseTime => window.__chartFastDragProbe.paints.filter(frame => frame.time >= releaseTime), beforeRelease)
      for (const { left, top } of paints) expect({ left, top }).toEqual(drop)
    }
  })
}
