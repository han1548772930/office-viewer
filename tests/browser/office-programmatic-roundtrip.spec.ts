import { expect, test } from '@playwright/test'
import { fileURLToPath } from 'node:url'
import { wasmTaskFixture } from './wasm-task-fixtures.ts'

// Public authoring API loaded by Vite, with actual parser and writer WASM.
test('imported CSV records retain multiline text, numeric scalars and formula-like text after native XLSX reopen', async ({ page }) => {
  await page.goto('/')
  const moduleUrl = (relative: string) => '/@fs/' + fileURLToPath(new URL(relative, import.meta.url)).replaceAll('\\', '/')
  const result = await page.evaluate(async ({ sdkUrl, adapterUrl, writeContext }) => {
    const { OfficeStudio, FOffice, createBlankWorkbook } = await import(sdkUrl)
    const { parseOfficeFile } = await import(adapterUrl)
    const workbook = createBlankWorkbook(); workbook.calculationMode = 'manual'
    const studio = new OfficeStudio({ workbook }), api = FOffice.newAPI(studio), book = api.getActiveWorkbook()
    try {
      await book.getActiveSheet().getRange('C4').importText('"北\r\n京";"1.234,5"\r\n"=1+1";"x""y"\r\n', { delimiter: 4, decimalSeparator: ',', groupSeparator: '.' })
      const writer = await import(new URL('/wasm-writer/office_writer.js', location.href).href); await writer.default()
      const output = await writer.write_office_utf8('workbook', new TextEncoder().encode(JSON.stringify(book.save())), writeContext, { format: 'xlsx' })
      try {
        const reopened = await parseOfficeFile(new File([output.copy_bytes()], 'imported-records.xlsx'))
        if (reopened.kind !== 'workbook') throw new Error('Expected workbook')
        return { cells: reopened.model.sheets[0].cells }
      } finally { output.free() }
    } finally { studio.dispose() }
  }, { sdkUrl: moduleUrl('../../packages/office-studio/src/index.ts'), adapterUrl: moduleUrl('../../packages/office-studio/src/services/wasmAdapter.ts'),
    writeContext: wasmTaskFixture('export', 'text-import-write') })
  expect(result.cells['3:2'].value).toBe('北\r\n京'); expect(result.cells['3:3'].value).toBe(1234.5)
  expect(result.cells['4:2'].value).toBe('=1+1'); expect(result.cells['4:2'].formula ?? null).toBeNull(); expect(result.cells['4:3'].value).toBe('x"y')
})

test('native XLSX Solver names retain local scope and reload editable constraints', async ({ page }) => {
  await page.goto('/')
  const moduleUrl = (relative: string) => '/@fs/' + fileURLToPath(new URL(relative, import.meta.url)).replaceAll('\\', '/')
  const result = await page.evaluate(async ({ writeContext, modelUrl, persistenceUrl, adapterUrl }) => {
    const { createBlankWorkbook, createCell } = await import(modelUrl)
    const { writeSheetSolverSettings, readSheetSolverSettings } = await import(persistenceUrl)
    const { parseOfficeFile } = await import(adapterUrl)
    const writer = await import(new URL('/wasm-writer/office_writer.js', location.href).href); await writer.default()
    const book = createBlankWorkbook(), sheet = book.sheets[0]; sheet.name = "Plan O'Brien"
    sheet.cells = { '0:0': createCell(0,0,2), '0:1': { ...createCell(0,1,6), formula: '=A1*3' } }
    const address = (column: number) => ({ sheetId: sheet.id, row: 0, column })
    writeSheetSolverSettings(book, { objective: address(1), changingCells: [address(0)], optimize: 'max', targetValue: 0,
      constraints: [{ left: address(0), relation: '<=', right: 2 }], nonNegative: true, precision: 1e-6, automaticScaling: false, maxIterations: 1000, maxTimeSeconds: 120 })
    const output = await writer.write_office_utf8('workbook', new TextEncoder().encode(JSON.stringify(book)), writeContext, { format: 'xlsx' })
    try {
      const parsed = await parseOfficeFile(new File([output.copy_bytes()], 'solver-roundtrip.xlsx'))
      if (parsed.kind !== 'workbook') throw new Error('Expected workbook')
      const restored = readSheetSolverSettings(parsed.model, parsed.model.sheets[0].id)
      return { name: parsed.model.sheets[0].name, settings: restored, sheetId: parsed.model.sheets[0].id }
    } finally { output.free() }
  }, { writeContext: wasmTaskFixture('export', 'solver-write'), modelUrl: moduleUrl('../../packages/office-studio/src/domain/model.ts'),
    persistenceUrl: moduleUrl('../../packages/office-studio/src/features/sheet-workbench/sheet-solver-persistence.ts'),
    adapterUrl: moduleUrl('../../packages/office-studio/src/services/wasmAdapter.ts') })
  expect(result.name).toBe("Plan O'Brien")
  expect(result.settings.objective).toEqual({ sheetId: result.sheetId, row: 0, column: 1 })
  expect(result.settings.changingCells).toEqual([{ sheetId: result.sheetId, row: 0, column: 0 }])
  expect(result.settings.constraints).toEqual([{ left: { sheetId: result.sheetId, row: 0, column: 0 }, relation: '<=', right: 2 }])
})

