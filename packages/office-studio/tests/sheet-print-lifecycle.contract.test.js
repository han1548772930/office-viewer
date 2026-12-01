import assert from 'node:assert/strict'
import { afterAll, beforeAll, test } from 'vitest'
import { createServer } from 'vite'
import { effectScope, shallowRef } from 'vue'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { toExcelWorkbookView } from '../src/services/excelViewAdapter.ts'
import { useSheetPrint } from '../src/components/spreadsheet/use-sheet-print.ts'

let server, OfficeStudio
beforeAll(async () => {
  server = await createServer({ server: { middlewareMode: true, hmr: false }, appType: 'custom', logLevel: 'error' })
  ;({ OfficeStudio } = await server.ssrLoadModule('/packages/office-studio/src/index.ts'))
})
afterAll(async () => { await server?.close() })

test('disposing the real studio before Vue replaces its host safely resets the print controller', () => {
  const workbook = createBlankWorkbook(); workbook.id = 'print-lifecycle'; workbook.calculationMode = 'manual'
  const studio = new OfficeStudio({ workbook }), source = shallowRef(studio), view = shallowRef(toExcelWorkbookView(studio.getWorkbookModel(workbook.id))), scope = effectScope()
  const controller = scope.run(() => useSheetPrint({ studio: () => source.value, workbook: () => view.value,
    sheetId: () => view.value.activeSheetId, userId: () => 'local-user', active: () => true, finishEdit: () => true,
    ranges: () => [], locale: () => 'en-US', user: () => ({ uid: 'local-user' }), canCopy: () => true,
    captureScreenshot: () => false, applyView: next => { view.value = next }, changed() {}, focus() {}, notify() {} }))
  try {
    controller.gridOpen.value = true
    assert.doesNotThrow(() => studio.dispose())
    assert.doesNotThrow(() => { view.value = { ...view.value } })
    assert.equal(controller.gridOpen.value, false)
    assert.equal(controller.prepared.value, undefined)
    const replacement = new OfficeStudio({ workbook })
    source.value = replacement
    view.value = toExcelWorkbookView(replacement.getWorkbookModel(workbook.id))
    assert.equal(replacement.isDisposed, false)
    replacement.dispose()
  } finally { scope.stop(); studio.dispose() }
})
