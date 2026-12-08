import { SHEET_CLEAR_COMMAND_IDS } from '../../src/features/sheet-workbench/sheet-clear-command.ts'
import { SHEET_MERGE_COMMAND_IDS } from '../../src/features/sheet-workbench/sheet-merge-command.ts'

import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { createApp, h, ref, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio'
import { FOffice } from '../../src/api/facade'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { createBlankWorkbook, createCell } from '../../src/domain/model'
import { applyExcelWorkbookView, parseCellKey, toExcelWorkbookView } from '../../src/services/excelViewAdapter'
import { prepareSheetViewFormulaModels } from '../../src/features/sheet-workbench/sheet-view-formulas'
import { SpreadsheetGeometry } from '../../src/rendering/spreadsheet/layout'
import { createSpreadsheetScene } from '../../src/rendering/spreadsheet/scene'
const copy = value => JSON.parse(JSON.stringify(value))
const initial = createBlankWorkbook()
initial.id = 'range-edit-fixture'; initial.name = '范围编辑'; initial.calculationMode = 'manual'
const sheet = initial.sheets[0]
sheet.defaultColumnWidth = 90; sheet.defaultRowHeight = 26
sheet.cells['0:0'] = createCell(0, 0, null)
sheet.cells['0:1'] = { ...createCell(0, 1, '首项'), richText: [{ text: '首项', style: { italic: true } }], metadata: { vendor: 'kept' } }
sheet.cells['0:1'].style.font.bold = true; sheet.cells['0:1'].style.fill = '#abcdef'
sheet.cells['0:2'] = { ...createCell(0, 2, 11), formula: '=5+6', display: '11', dataType: 'formula', cachedDataType: 'number', hyperlink: 'https://example.test', metadata: { formulaError: 'obsolete', extension: 'kept' } }
sheet.cells['0:2'].style.font.italic = true
for (const cell of Object.values(sheet.cells)) {
  cell.style.wrapStrategy ??= cell.style.wrap ? 'wrap' : 'overflow'
  cell.authoredStyle = copy(cell.style); cell.styleMaterialized = true
}
// A standalone parent has no previous domain model; use its formal DTO path.
Object.assign(initial, prepareSheetViewFormulaModels(toExcelWorkbookView(initial)).workbook)
const studio = new OfficeStudio({ workbook: initial }), api = FOffice.newAPI(studio)
const standalone = new URLSearchParams(location.search).has('standalone')
let base = copy(initial)
let canceledProtection = false
const standaloneUndo = [], standaloneRedo = []
const view = ref(toExcelWorkbookView(initial)), dark = ref(false), variant = ref('classic'), notices = [], requests = [], emitted = [], valueChanges = []
watch(() => studio.editor.workbook.model, model => { if (!standalone) view.value = toExcelWorkbookView(model) }, { flush: 'sync' })
studio.events.addEvent('SheetMergeConfirmationRequested', event => requests.push(copy(event)))
studio.events.addEvent('SheetValueChanged', event => valueChanges.push(copy(event)))
studio.events.addEvent('BeforeCommandExecute', event => {
  if (canceledProtection && ['sheet.command.set-range-protection', 'sheet.command.remove-range-protection', 'sheet.command.add-worksheet-protection', 'sheet.command.delete-worksheet-protection'].includes(event.id)) event.cancel = true
})
const current = () => standalone ? base : studio.editor.workbook.model
window.rangeEditorFixture = {
  snapshot: () => copy(current()), notifications: () => copy(notices), requests: () => copy(requests),
  revision: () => studio.getWorkbookRevision(current().id), valueChanges: () => copy(valueChanges),
  history: () => { const unit = studio.editor.history.units[studio.activeWorkbookId]; return { undo: unit?.undo.length ?? 0, redo: unit?.redo.length ?? 0, emits: emitted.length } },
  appearance: (value, layout) => { dark.value = value; studio.toggleDarkMode(value); variant.value = layout },
  command: (id, ranges, extra = {}) => studio.executeCommandSync(id, { unitId: current().id, sheetId: current().sheets[0].id, ranges, ...extra }),
  apiClear: (method, address) => api.getActiveWorkbook().getActiveSheet().getRange(address)[method](),
  change: () => api.getActiveWorkbook().getActiveSheet().getRange('D3').setValue('new revision'),
  permissions: patch => studio.setWorkbookProtectionPermissions(current().id, patch),
  cancelProtection: value => { canceledProtection = value },
  standaloneHistory: () => ({ undo: standaloneUndo.length, redo: standaloneRedo.length }),
  protect: () => {
    const model = copy(current()); model.sheets[0].rangeProtectionRules = [{ id: 'locked', permissionId: 'locked-p', ownerUserId: 'owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 2 }] }]
    if (standalone) { base = model; view.value = toExcelWorkbookView(model) } else studio.editor.workbook.replace(model)
  },
  seed: (mode) => {
    const model = copy(initial), sheet = model.sheets[0]
    if (mode === 'merged') {
      sheet.cells = { '0:0': createCell(0, 0, 'first'), '4:4': createCell(4, 4, 'second') }
      sheet.mergedRanges = [{ startRow: 0, endRow: 0, startCol: 0, endCol: 1 }, { startRow: 4, endRow: 4, startCol: 4, endCol: 5 }]
      sheet.cells['0:0'].style.font.bold = true
    }
    if (mode === 'filtered') {
      sheet.cells = {}; for (let row = 0; row < 3; row++) sheet.cells[row + ':0'] = createCell(row, 0, 'row ' + row)
      sheet.hiddenRows = [2]; sheet.autoFilter = { range: { startRow: 0, endRow: 2, startCol: 0, endCol: 0 }, columns: { 0: { kind: 'values', selectedItems: ['row 2'] } }, filteredRows: [1] }
    }
    if (mode === 'hyperlink-selection') {
      sheet.cells['0:2'].hyperlink = null
    }
    if (mode === 'rich-hyperlinks') {
      sheet.defaultColumnWidth = 270
      sheet.cells = { '0:0': createCell(0, 0, 'First  /  Second') }
    }
    if (mode === 'find-column') {
      sheet.cells = { '1:0': createCell(1, 0, 'alpha'), '1:1': createCell(1, 1, 'alpha') }
    }
    if (mode === 'find-workbook') {
      sheet.cells = {}; sheet.name = '空表'
      model.sheets = [
        { ...copy(sheet), id: 'find-before', name: '前表', cells: { '0:0': createCell(0, 0, 'alpha') } },
        sheet,
        { ...copy(sheet), id: 'find-after', name: '后表', cells: { '0:0': createCell(0, 0, 'alpha') } },
      ]
    }
    for (const sheet of model.sheets) for (const cell of Object.values(sheet.cells)) {
      cell.style.wrapStrategy ??= cell.style.wrap ? 'wrap' : 'overflow'
      cell.authoredStyle = copy(cell.style); cell.styleMaterialized = true
    }
    if (standalone) { base = model; view.value = toExcelWorkbookView(model) } else { studio.editor.workbook.replace(model); studio.editor.history.clear(studio.activeWorkbookId) }
    emitted.length = 0
  },
  save: () => JSON.stringify(current()),
  reopen: value => api.createWorkbook({ ...JSON.parse(value), id: 'range-edit-reopened' }),
  switchWorkbook: () => { const model = createBlankWorkbook(); model.id = 'range-other'; model.name = '其他工作簿'; api.createWorkbook(model) },
  rect: address => {
    const position = parseCellKey(address), element = document.querySelector('.spreadsheet-canvas'), scroll = element.querySelector('.canvas-scroll')
    const bounds = element.getBoundingClientRect(), geometry = new SpreadsheetGeometry(view.value.sheets[0])
    const rect = geometry.cellRect(position.row, position.col, { width: bounds.width, height: bounds.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1 })
    return { x: bounds.left + rect.x + Math.min(12, rect.width / 2), y: bounds.top + rect.y + rect.height / 2 }
  },
  hyperlinkPoint: (key, offset) => {
    const element = document.querySelector('.spreadsheet-canvas'), scroll = element.querySelector('.canvas-scroll'), bounds = element.getBoundingClientRect()
    const scene = createSpreadsheetScene(new SpreadsheetGeometry(view.value.sheets[0]), {
      width: bounds.width, height: bounds.height, scrollLeft: scroll.scrollLeft, scrollTop: scroll.scrollTop, zoom: 1,
    }, { activeCell: key, selectedCells: [] })
    const hit = scene.hyperlinkHits.find(item => item.key === key && item.offset === offset)
    if (!hit) throw new Error('No drawable hyperlink at the requested text offset')
    return { x: bounds.left + hit.x + hit.width / 2, y: bounds.top + hit.y }
  },
}
createApp({ render: () => h(ConfigProvider, { theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm } }, {
  default: () => h(ExcelWorkbench, { modelValue: view.value, studio: standalone ? undefined : studio,
    canUndo: standalone ? standaloneUndo.length > 0 : studio.editor.canUndo, canRedo: standalone ? standaloneRedo.length > 0 : studio.editor.canRedo, ribbonVariant: variant.value,
    'onUpdate:modelValue': value => { emitted.push(copy(value)); if (standalone) { standaloneUndo.push(copy(base)); standaloneRedo.length = 0; base = applyExcelWorkbookView(base, value); view.value = value } else studio.editor.replaceWorkbookFromView(value, studio.regionalSettings.region.value) },
    onUndo: () => { if (!standalone) return api.getActiveWorkbook().undo(); const previous = standaloneUndo.pop(); if (previous) { standaloneRedo.push(copy(base)); base = previous; view.value = toExcelWorkbookView(base) } },
    onRedo: () => { if (!standalone) return api.getActiveWorkbook().redo(); const next = standaloneRedo.pop(); if (next) { standaloneUndo.push(copy(base)); base = next; view.value = toExcelWorkbookView(base) } },
    onNotify: value => notices.push(copy(value)),
  }),
}) }).mount('#app')
window.addEventListener('pagehide', () => studio.dispose(), { once: true })

window.sheetCommandIds = { SHEET_MERGE_COMMAND_IDS, SHEET_CLEAR_COMMAND_IDS }
