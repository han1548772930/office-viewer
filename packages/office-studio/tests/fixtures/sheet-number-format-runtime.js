import { SHEET_NUMBER_FORMAT_COMMANDS } from '../../src/features/sheet-workbench/sheet-number-format-command.ts'

import 'antdv-next/dist/reset.css'
import 'antdv-next/dist/antd.css'
import { computed, createApp, h, ref, watch } from 'vue'
import { ConfigProvider, theme } from 'antdv-next'
import { OfficeStudio } from '../../src/api/office-studio'
import { CalculationMode } from '../../src/api/formula-public-contract'
import { FOffice } from '../../src/api/facade'
import ExcelWorkbench from '../../src/components/ExcelWorkbench.vue'
import { createBlankWorkbook, createCell } from '../../src/domain/model'
import { toExcelWorkbookView } from '../../src/services/excelViewAdapter'
import { refreshWorkbookCellStyles, setSheetCellStyleProperties } from '../../src/features/sheet-workbench/sheet-style-inheritance'
const copy = value => JSON.parse(JSON.stringify(value))
const initial = createBlankWorkbook()
initial.id = 'sheet-number-format-fixture'; initial.name = '数字格式'; initial.calculationMode = 'manual'
const sheet = initial.sheets[0]
sheet.rowCount = 200; sheet.columnCount = 26
sheet.cells['0:0'] = createCell(0, 0, 12.25)
sheet.cells['0:1'] = { ...createCell(0, 1, '00123'), dataType: 'text' }
sheet.cells['0:2'] = { ...createCell(0, 2, .1225), formula: '=A1/100', dataType: 'formula', cachedDataType: 'number' }
sheet.cells['0:3'] = { ...createCell(0, 3, null), formula: '=UNSUPPORTED()', dataType: 'formula', cachedDataType: null, display: 'source 25%' }
sheet.cells['1:0'] = createCell(1, 0, .25)
const studio = new OfficeStudio({ workbook: initial, currentUserId: 'local-user', initialFormulaComputing: CalculationMode.NO_CALCULATION })
const studioTheme = studio.getCurrentTheme()
studioTheme.primary[600] = '#3064c7'
studio.setTheme(studioTheme)
const api = FOffice.newAPI(studio)
// Hosts may set the date system only on the workbook; Canvas and both editors must inherit it.
const viewFor = model => {
  const result = toExcelWorkbookView(model)
  for (const sheet of result.sheets) delete sheet.date1904
  return result
}
const view = ref(viewFor(studio.editor.workbook.model))
const dark = ref(false), variant = ref('classic'), canceled = ref(false), commands = [], notifications = []
const direction = computed(() => ['ar-SA', 'fa-IR'].includes(studio.regionalSettings.locale.value) ? 'rtl' : 'ltr')
watch(() => studio.editor.workbook.model, model => { view.value = viewFor(model) }, { flush: 'sync' })
studio.events.addEvent('CommandExecuted', event => { commands.push(copy(event)) })
studio.events.addEvent('BeforeCommandExecute', event => { if (canceled.value && event.id === 'sheet.command.set-number-format') event.cancel = true })
window.sheetFormatFixture = {
  snapshot: () => copy(studio.editor.workbook.model),
  revision: () => studio.getWorkbookRevision(studio.activeWorkbookId),
  history: () => {
    const unit = studio.editor.history.units[studio.activeWorkbookId]
    return { undo: unit.undo.length, redo: unit.redo.length }
  },
  isDirty: () => studio.editor.history.isDirty(studio.activeWorkbookId),
  formatFromApi: (address, pattern) => api.getActiveWorkbook().getActiveSheet().getRange(address).setNumberFormat(pattern),
  select: (ranges, primary, activeRangeIndex) => {
    const model = studio.editor.workbook.model
    studio.setSelections(model.id, model.activeSheetId, ranges.map(range => ({ rangeType: 0, ...range })), { primary, activeRangeIndex })
  },
  selected: () => copy(studio.getSelectionState()),
  save: () => copy(api.getActiveWorkbook().save()),
  commands: () => copy(commands),
  notifications: () => copy(notifications),
  cancelFormats: value => { canceled.value = value },
  appearance: (isDark, language = 'zh-CN') => { dark.value = isDark; studio.toggleDarkMode(isDark); studio.regionalSettings.setLocale(language) },
  region: value => { studio.regionalSettings.setRegion(value) },
  seedCells: (entries, date1904 = false, options = {}) => {
    const next = copy(studio.editor.workbook.model)
    next.date1904 = date1904
    next.sheets[0].cells = {}
    Object.assign(next.sheets[0], options)
    for (const { row = 0, column = 0, value, pattern = 'General' } of entries) {
      const cell = createCell(row, column, value)
      setSheetCellStyleProperties(cell, { numberFormat: pattern })
      next.sheets[0].cells[row + ':' + column] = cell
    }
    refreshWorkbookCellStyles(next, undefined, false, studio.regionalSettings.region.value)
    studio.editor.workbook.replace(next)
    studio.editor.history.clear(studio.activeWorkbookId)
  },
  variant: value => { variant.value = value },
  externalUpdate: ({ cells = [], date1904 }) => {
    const next = copy(studio.editor.workbook.model)
    if (date1904 !== undefined) next.date1904 = date1904
    for (const { row = 0, column = 0, changes } of cells) {
      const key = row + ':' + column
      const previous = next.sheets[0].cells[key] ?? createCell(row, column, null)
      next.sheets[0].cells[key] = { ...previous, ...changes, style: { ...previous.style, ...changes.style } }
      if (changes.style) setSheetCellStyleProperties(next.sheets[0].cells[key], changes.style)
    }
    studio.editor.workbook.replace(next)
  },
  reopen: snapshot => { api.createWorkbook({ ...JSON.parse(snapshot), id: 'sheet-number-format-reopened' }) },
  restrictFirstCell: () => {
    const workbook = api.getActiveWorkbook(), sheet = workbook.getActiveSheet()
    sheet.getRange('A1').setValue(12)
    sheet.setDataValidation('A1', { type: 'whole', operator: 'between', formula1: '1', formula2: '20',
      allowBlank: false, errorStyle: 'stop', error: '请输入 1 到 20 之间的整数。' })
    studio.editor.history.clear(workbook.getId())
  },
  denyEdit: () => {
    const next = copy(studio.editor.workbook.model)
    next.sheets[0].rangeProtectionRules = [{ id: 'denied-format', permissionId: 'denied-format-permission',
      ownerUserId: 'remote-owner', allowedUserIds: [], editState: 'onlyMe', viewState: 'othersCanView', description: '',
      ranges: [{ startRow: 0, endRow: 0, startCol: 0, endCol: 3 }] }]
    studio.editor.workbook.replace(next)
  },
}
createApp({ render: () => h(ConfigProvider, {
  direction: direction.value, theme: { algorithm: dark.value ? theme.darkAlgorithm : theme.defaultAlgorithm, token: { colorPrimary: '#3064c7' } },
}, { default: () => h(ExcelWorkbench, {
  modelValue: view.value, studio, canUndo: studio.editor.canUndo, canRedo: studio.editor.canRedo, ribbonVariant: variant.value,
  'onUpdate:modelValue': value => { studio.editor.replaceWorkbookFromView(value, studio.regionalSettings.region.value) },
  onUndo: () => { api.getActiveWorkbook().undo() },
  onRedo: () => { api.getActiveWorkbook().redo() },
  onNotify: value => { notifications.push(copy(value)) },
}) }) }).mount('#app')
window.addEventListener('pagehide', () => studio.dispose(), { once: true })

window.sheetCommandIds = { SHEET_NUMBER_FORMAT_COMMANDS }
