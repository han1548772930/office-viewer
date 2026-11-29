import { expect, test } from '@playwright/test'
import type { WorkbookModel } from '../../packages/office-studio/src/domain/model'
import type { SheetWatermarkModel, SheetWatermarkType } from '../../packages/office-studio/src/domain/sheet-watermark'
import type { WasmTaskMetrics } from '../../packages/office-studio/src/platform/wasm/task-protocol'

// Deferred real binary IO contracts; regenerate matching WASM during unified
// validation. Opening in an independent Office application remains separate.
interface Result {
  author: SheetWatermarkModel; effective: SheetWatermarkModel; liveAuthor: SheetWatermarkModel; undone?: SheetWatermarkModel; historyDelta: number
  first: WorkbookModel; after: WorkbookModel; warnings: unknown[][]; sizes: number[]
  writeMetrics: WasmTaskMetrics; writeAgainMetrics: WasmTaskMetrics; parseMetrics: WasmTaskMetrics
}
async function roundtrip(page: import('@playwright/test').Page, options: { type: SheetWatermarkType; repeat: boolean; global?: boolean }): Promise<Result> {
  await page.goto('/packages/office-studio/tests/fixtures/sheet-watermark-office.html')
  await page.waitForFunction(() => 'sheetWatermarkOffice' in window)
  return page.evaluate(options => (window as unknown as { sheetWatermarkOffice: { roundtrip(options: { type: SheetWatermarkType; repeat: boolean; global?: boolean }): Promise<Result> } }).sheetWatermarkOffice.roundtrip(options), options)
}

for (const [type, repeat] of [['text', true], ['text', false], ['image', false], ['userInfo', true]] as const) {
  test(`real ${type}/${repeat ? 'repeat' : 'single'} author survives history and two XLSX roundtrips`, async ({ page }) => {
    const value = await roundtrip(page, { type, repeat })
    expect(value.historyDelta).toBe(1); expect(value.undone).toBeUndefined(); expect(value.liveAuthor).toEqual(value.author)
    expect(value.first.watermark).toEqual(value.effective); expect(value.after.watermark).toEqual(value.first.watermark)
    expect(value.first.sheets[0]!.cells['0:0']!.value).toBe('Opaque foreground cell')
    expect(value.first.sheets).toHaveLength(2); expect(value.warnings).toEqual([[], []]); expect(value.sizes.every(size => size > 0)).toBe(true)
    expect('officeSheetWatermarkTile' in value.first).toBe(false)
    expect(value.writeMetrics.boundary.outputCopies).toBe(1); expect(value.writeAgainMetrics.boundary.outputCopies).toBe(1)
    expect(value.parseMetrics.transport.inputTransfers).toBe(1)
  })
}

for (const type of ['text', 'image'] as const) {
  test(`global ${type} presentation exports its effective value without changing document author data`, async ({ page }) => {
    const value = await roundtrip(page, { type, repeat: true, global: true })
    expect(value.liveAuthor).toEqual(value.author); expect(value.historyDelta).toBe(1)
    expect(value.first.watermark).toEqual(value.effective); expect(value.after.watermark).toEqual(value.effective)
    if (type === 'text') expect(value.effective.config.text!.content).toBe('GLOBAL A <&> 😀')
    else expect(value.after.watermark!.config.image!.resource!.metadata!.originalSourceUrl).toBe('https://example.test/author-image.png')
  })
}
