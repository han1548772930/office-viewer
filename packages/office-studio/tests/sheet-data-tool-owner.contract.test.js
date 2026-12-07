import assert from 'node:assert/strict'
import { test } from 'vitest'
import { effectScope, nextTick, shallowReactive } from 'vue'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { FOffice } from '../src/api/facade.ts'
import { createBlankWorkbook, createCell } from '../src/domain/model.ts'
import { useSheetTextToColumns } from '../src/components/spreadsheet/use-sheet-text-to-columns.ts'
import { useSheetTextImport } from '../src/components/spreadsheet/use-sheet-text-import.ts'
import { useSheetXmlImport } from '../src/components/spreadsheet/use-sheet-xml-import.ts'
import { useSheetRemoveDuplicates } from '../src/components/spreadsheet/use-sheet-remove-duplicates.ts'
import { useSheetGoalSeek } from '../src/components/spreadsheet/use-sheet-goal-seek.ts'
import { useSheetSolver } from '../src/components/spreadsheet/use-sheet-solver.ts'

const editors = [
  ['text-to-columns', useSheetTextToColumns], ['text-import', useSheetTextImport],
  ['xml-import', useSheetXmlImport], ['remove-duplicates', useSheetRemoveDuplicates],
  ['goal-seek', useSheetGoalSeek], ['solver', useSheetSolver],
]
for (const [name, createEditor] of editors) {
  for (const retirement of ['inactive', 'blocked', 'revision', 'missing-id']) {
    test(`${name} closes when ${retirement} retires its owner in the opening tick`, async t => {
      const model = createBlankWorkbook(); model.calculationMode = 'manual'
      model.sheets[0].cells['0:0'] = createCell(0, 0, 'first,second')
      const studio = new OfficeStudio({ workbook: model }), book = FOffice.newAPI(studio).getActiveWorkbook()
      const state = shallowReactive({ studio, unitId: book.getId(), sheetId: book.getActiveSheet().getSheetId(),
        userId: studio.currentUserId, active: true, blocked: false,
        ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 0 }] })
      const scope = effectScope(), messages = []
      let focusCount = 0, refreshed = 0
      const editor = scope.run(() => createEditor({ state: () => state, focus: () => focusCount++,
        refresh: () => refreshed++, notify: message => messages.push(message) }))
      t.onTestFinished(() => { editor.close(false); scope.stop(); studio.dispose() })
      const before = JSON.stringify(studio.getWorkbookModel(book.getId()))
      assert.equal(editor.open(), true)
      assert.equal(editor.request.value !== undefined, true)
      if (retirement === 'inactive') state.active = false
      if (retirement === 'blocked') state.blocked = true
      if (retirement === 'missing-id') state.unitId = undefined
      if (retirement === 'revision') book.getActiveSheet().getRange('D1').setValue('later edit')
      await nextTick()
      assert.equal(editor.request.value === undefined, true, 'retired owner must release the dialog')
      assert.equal(editor.busy.value, false)
      assert.equal(focusCount, 0); assert.equal(refreshed, 0); assert.deepEqual(messages, [])
      assert.equal(book.getActiveSheet().getRange('A1').getValue(), 'first,second')
      if (retirement === 'revision') {
        assert.equal(book.getActiveSheet().getRange('D1').getValue(), 'later edit')
        assert.equal(studio.getWorkbookRevision(book.getId()), 1)
      } else {
        assert.equal(JSON.stringify(studio.getWorkbookModel(book.getId())), before)
        assert.equal(studio.getWorkbookRevision(book.getId()), 0)
      }
      state.active = true; state.blocked = false; state.unitId = book.getId()
      await nextTick()
      assert.equal(editor.open(), true, 'the current owner can reopen after retirement')
      editor.close(false)
    })
  }
}
