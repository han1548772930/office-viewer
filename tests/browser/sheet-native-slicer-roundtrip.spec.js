import { expect, test } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { writeFile } from 'node:fs/promises'
import { wasmTaskFixture } from './wasm-task-fixtures.ts'

const moduleUrl = relative => '/@fs/' + fileURLToPath(new URL(relative, import.meta.url)).replaceAll('\\', '/')

test('Excel native table slicer and pivot timeline retain filtering, history and native XLSX reopen', async ({ page }, testInfo) => {
  test.setTimeout(180_000)
  const errors = []
  page.on('pageerror', error => errors.push(error.message))
  await page.addInitScript(() => Object.defineProperty(navigator, 'gpu', { configurable: true, value: undefined }))
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  const runtime = await page.evaluateHandle(() => import('/src/runtime.ts'))
  let imported
  try {
    imported = await runtime.evaluateHandle(async (runtime, urls) => {
      const parser = await import(urls.adapter)
      const response = await fetch(urls.sample)
      const parsed = await parser.parseOfficeFile(new File([await response.arrayBuffer()], 'native-excel-slicer-timeline.xlsx'))
      if (parsed.kind !== 'workbook') throw new Error('Expected native workbook')
      const book = runtime.officeAPI.createWorkbook(parsed.model)
      const table = book.getSlicers().find(item => item.getModel().name === 'RegionTableControl')
      const report = book.getSlicers().find(item => item.getModel().name === 'RegionReportControl')
      const timeline = book.getTimelines().find(item => item.getModel().name === 'DateReportControl')
      if (!table || !report || !timeline) throw new Error('All three Excel controls must import')
      book.getSheetBySheetId(table.getSubUnitId()).activate()
      return { runtime, parser, book, table, report, timeline }
    }, { adapter: moduleUrl('../../packages/office-studio/src/services/wasmAdapter.ts'),
      sample: moduleUrl('../fixtures/exchange/native-excel-slicer-timeline.xlsx') })
    const initial = await imported.evaluate(({ book, table, report, timeline }) => ({
      count: book.getSlicers().length, timelines: book.getTimelines().length,
      tableId: table.getId(), items: table.getItemLabels(), connections: report.getConnections(),
      timelineConnections: timeline.getConnections(),
    }))
    expect(initial.count).toBe(2); expect(initial.timelines).toBe(1)
    expect(initial.connections.pivotTables).toHaveLength(1)
    expect(initial.timelineConnections).toEqual(initial.connections)
    const north = initial.items.indexOf('North'); expect(north).toBeGreaterThanOrEqual(0)
    await page.locator(`[data-slicer-id="${initial.tableId}"] [data-slicer-control="item"][data-slicer-index="${north}"]`).first().click()
    await expect.poll(() => imported.evaluate(({ table }) => table.getSelectedItems())).toEqual(['North'])
    const filtered = await imported.evaluate(({ book, table, runtime }) => {
      const model = runtime.studio.getWorkbookModel(book.getId())
      return { hidden: model.tables[0].autoFilter.filteredRows, history: runtime.studio.editor.history.units[book.getId()].undo.length,
        selected: table.getSelectedItems() }
    })
    expect(filtered.hidden).toEqual([2, 3, 5]); expect(filtered.history).toBe(1)
    await imported.evaluate(({ book }) => book.undo())
    expect(await imported.evaluate(({ table }) => table.getSelectedItems())).toBeUndefined()
    await imported.evaluate(({ book }) => book.redo())
    expect(await imported.evaluate(({ table }) => table.getSelectedItems())).toEqual(['North'])
    const selected = await imported.evaluate(async ({ book, report, timeline, runtime }) => {
      book.getSheetBySheetId(report.getSubUnitId()).activate()
      const region = await report.setItems(['South']) === report
      const dates = await timeline.setDateRange({ startDate: 46023, endDate: 46026 })
      const model = runtime.studio.getWorkbookModel(book.getId()), pivot = model.pivotTables[0]
      const sheet = model.sheets.find(sheet => sheet.id === pivot.anchor.subUnitId)
      return { region, dates, selected: report.getSelectedItems(), dateRange: timeline.getDateRange(),
        values: pivot.generatedCellKeys.map(key => sheet.cells[key]?.value),
        history: runtime.studio.editor.history.units[book.getId()].undo.length }
    })
    expect(selected.region).toBe(true); expect(selected.dates).toBe(true)
    expect(selected.selected).toEqual(['South'])
    expect(selected.dateRange).toEqual({ startDate: 46023, endDate: 46026 })
    expect(selected.values).toContain('South'); expect(selected.values.filter(value => typeof value === 'number')).toEqual([15, 15])
    expect(selected.history).toBe(3)
    const reopened = await imported.evaluate(async ({ book, parser, runtime }, writeContext) => {
      const writer = await import('/wasm-writer/office_writer.js'); await writer.default()
      const output = await writer.write_office_utf8('workbook', new TextEncoder().encode(JSON.stringify(book.save())), writeContext, { format: 'xlsx' })
      let bytes
      try { bytes = output.copy_bytes() } finally { output.free() }
      const parsed = await parser.parseOfficeFile(new File([bytes], 'native-slicer-edited.xlsx'))
      if (parsed.kind !== 'workbook') throw new Error('Expected native workbook on reopen')
      const restored = runtime.officeAPI.createWorkbook(parsed.model)
      return { bytes: Array.from(bytes), slicers: restored.getSlicers().map(slicer => ({ name: slicer.getModel().name,
        selected: slicer.getSelectedItems(), connections: slicer.getConnections() })),
        timelines: restored.getTimelines().map(timeline => ({ name: timeline.getModel().name, range: timeline.getDateRange() })),
        tableHidden: parsed.model.tables[0].autoFilter.filteredRows,
        diagnostics: parsed.model.metadata?.nativeSlicerDiagnostics }
    }, wasmTaskFixture('export', 'native-slicer-export'))
    await writeFile(testInfo.outputPath('exported-native-slicer.xlsx'), Buffer.from(reopened.bytes))
    await writeFile(testInfo.outputPath('native-slicer-contract.json'), JSON.stringify({ initial, filtered, selected,
      reopened: { ...reopened, bytes: undefined } }, null, 2))
    expect(reopened.slicers.find(item => item.name === 'RegionTableControl')?.selected).toEqual(['North'])
    expect(reopened.slicers.find(item => item.name === 'RegionReportControl')?.selected).toEqual(['South'])
    // Omitted useWholeDay retains exact serial bounds. XLSX writes this mode explicitly.
    expect(reopened.timelines).toEqual([{ name: 'DateReportControl', range: { ...selected.dateRange, useWholeDay: false } }])
    expect(reopened.tableHidden).toEqual([2, 3, 5])
    // Disposing while the host is mounted must retire its observers safely.
    await runtime.evaluate(runtime => runtime.studio.dispose())
    await expect(page.locator('.app-shell')).toHaveCount(0)
    expect(errors).toEqual([])
  } finally {
    await imported?.dispose()
    await runtime.dispose()
  }
})

test('disposing Studio retires both cached workspace editors before their models are released', async ({ page }) => {
  const errors = []
  page.on('pageerror', error => errors.push(error.message))
  await page.goto('/')
  await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
  const runtime = await page.evaluateHandle(() => import('/src/runtime.ts'))
  try {
    await runtime.evaluate(({ officeAPI }) => officeAPI.setActiveKind('document'))
    await expect(page.locator('.document-workbench')).toBeVisible()
    await runtime.evaluate(({ officeAPI }) => officeAPI.setActiveKind('workbook'))
    await expect(page.getByRole('grid', { name: '工作表画布', exact: true })).toBeVisible()
    await runtime.evaluate(({ studio }) => studio.dispose())
    await expect(page.locator('.app-shell')).toHaveCount(0)
    await page.keyboard.press('Control+z')
    await page.keyboard.press('Control+s')
    await page.evaluate(() => { location.hash = '#docs' })
    await expect(page.locator('.excel-workbench, .document-workbench')).toHaveCount(0)
    expect(await runtime.evaluate(({ studio }) => Object.keys(studio.editor.history.units))).toEqual([])
    expect(errors).toEqual([])
  } finally { await runtime.dispose() }
})
